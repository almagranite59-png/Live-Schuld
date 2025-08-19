/**** ===================== QUICKBOOKS INTEGRATION ===================== ****/

// QuickBooks API Configuration
const QUICKBOOKS_CONFIG = {
  // Your QuickBooks credentials
  CLIENT_ID: 'ABAZ3dPZQfN6iJyuKW9cF1DeB6N6YRIX7jfj4sokpzvoYbnDS5',
  CLIENT_SECRET: 'wIRfRhrvf7Vre581PJCaSC4vfnLnkzHtFYsduTPV',
  
  // These will be set in Script Properties
  REDIRECT_URI: null,
  ENVIRONMENT: 'sandbox', // or 'production'
  
  // API endpoints
  SANDBOX_BASE: 'https://sandbox-accounts.platform.intuit.com',
  PRODUCTION_BASE: 'https://accounts.platform.intuit.com',
  API_BASE: 'https://sandbox-quickbooks.api.intuit.com', // will change based on environment
  
  // Scopes needed for invoice creation
  SCOPES: ['com.intuit.quickbooks.accounting']
};

// QuickBooks OAuth and API functions
function getQuickBooksConfig() {
  const props = PropertiesService.getScriptProperties();
  return {
    CLIENT_ID: QUICKBOOKS_CONFIG.CLIENT_ID, // Use hardcoded value
    CLIENT_SECRET: QUICKBOOKS_CONFIG.CLIENT_SECRET, // Use hardcoded value
    REDIRECT_URI: props.getProperty('QUICKBOOKS_REDIRECT_URI'),
    ENVIRONMENT: props.getProperty('QUICKBOOKS_ENVIRONMENT', 'sandbox'),
    ACCESS_TOKEN: props.getProperty('QUICKBOOKS_ACCESS_TOKEN'),
    REFRESH_TOKEN: props.getProperty('QUICKBOOKS_REFRESH_TOKEN'),
    REALM_ID: props.getProperty('QUICKBOOKS_REALM_ID')
  };
}

function setQuickBooksConfig(config) {
  const props = PropertiesService.getScriptProperties();
  Object.keys(config).forEach(key => {
    if (config[key] !== null && config[key] !== undefined) {
      props.setProperty(`QUICKBOOKS_${key}`, config[key]);
    }
  });
}

function getQuickBooksBaseUrl() {
  const config = getQuickBooksConfig();
  return config.ENVIRONMENT === 'production' 
    ? QUICKBOOKS_CONFIG.PRODUCTION_BASE 
    : QUICKBOOKS_CONFIG.SANDBOX_BASE;
}

function getQuickBooksApiUrl() {
  const config = getQuickBooksConfig();
  return config.ENVIRONMENT === 'production'
    ? 'https://quickbooks.api.intuit.com'
    : 'https://sandbox-quickbooks.api.intuit.com';
}

// OAuth flow functions
function getQuickBooksAuthUrl() {
  const config = getQuickBooksConfig();
  if (!config.REDIRECT_URI) {
    throw new Error('QuickBooks REDIRECT_URI must be configured in Script Properties');
  }
  
  const baseUrl = getQuickBooksBaseUrl();
  const scopes = QUICKBOOKS_CONFIG.SCOPES.join(' ');
  
  const authUrl = `${baseUrl}/oauth/v1/authorize?` + 
    `client_id=${encodeURIComponent(config.CLIENT_ID)}` +
    `&response_type=code` +
    `&scope=${encodeURIComponent(scopes)}` +
    `&redirect_uri=${encodeURIComponent(config.REDIRECT_URI)}` +
    `&state=${encodeURIComponent(ScriptApp.getOAuthToken())}`;
  
  console.log('🔗 QuickBooks Authorization URL:', authUrl);
  return authUrl;
}

function handleQuickBooksCallback(code, realmId, state) {
  try {
    const config = getQuickBooksConfig();
    const tokenUrl = `${getQuickBooksBaseUrl()}/oauth/v1/tokens/bearer`;
    
    const payload = {
      grant_type: 'authorization_code',
      code: code,
      redirect_uri: config.REDIRECT_URI
    };
    
    const response = UrlFetchApp.fetch(tokenUrl, {
      method: 'POST',
      payload: payload,
      headers: {
        'Authorization': 'Basic ' + Utilities.base64Encode(`${config.CLIENT_ID}:${config.CLIENT_SECRET}`),
        'Content-Type': 'application/x-www-form-urlencoded'
      }
    });
    
    if (response.getResponseCode() === 200) {
      const tokenData = JSON.parse(response.getContentText());
      
      // Store tokens and realm ID
      setQuickBooksConfig({
        ACCESS_TOKEN: tokenData.access_token,
        REFRESH_TOKEN: tokenData.refresh_token,
        REALM_ID: realmId
      });
      
      console.log('✅ QuickBooks OAuth successful');
      return true;
    } else {
      console.error('❌ QuickBooks OAuth failed:', response.getContentText());
      return false;
    }
  } catch (error) {
    console.error('❌ QuickBooks callback error:', error);
    return false;
  }
}

function refreshQuickBooksToken() {
  try {
    const config = getQuickBooksConfig();
    if (!config.REFRESH_TOKEN) {
      throw new Error('No refresh token available');
    }
    
    const tokenUrl = `${getQuickBooksBaseUrl()}/oauth/v1/tokens/bearer`;
    const payload = {
      grant_type: 'refresh_token',
      refresh_token: config.REFRESH_TOKEN
    };
    
    const response = UrlFetchApp.fetch(tokenUrl, {
      method: 'POST',
      payload: payload,
      headers: {
        'Authorization': 'Basic ' + Utilities.base64Encode(`${config.CLIENT_ID}:${config.CLIENT_SECRET}`),
        'Content-Type': 'application/x-www-form-urlencoded'
      }
    });
    
    if (response.getResponseCode() === 200) {
      const tokenData = JSON.parse(response.getContentText());
      
      // Update tokens
      setQuickBooksConfig({
        ACCESS_TOKEN: tokenData.access_token,
        REFRESH_TOKEN: tokenData.refresh_token || config.REFRESH_TOKEN
      });
      
      console.log('✅ QuickBooks token refreshed');
      return true;
    } else {
      console.error('❌ QuickBooks token refresh failed:', response.getContentText());
      return false;
    }
  } catch (error) {
    console.error('❌ QuickBooks token refresh error:', error);
    return false;
  }
}

// API request helper with token refresh
function makeQuickBooksRequest(endpoint, method = 'GET', data = null) {
  try {
    const config = getQuickBooksConfig();
    if (!config.ACCESS_TOKEN || !config.REALM_ID) {
      throw new Error('QuickBooks not authenticated. Please complete OAuth setup.');
    }
    
    const apiUrl = getQuickBooksApiUrl();
    const url = `${apiUrl}/v3/company/${config.REALM_ID}${endpoint}`;
    
    const options = {
      method: method,
      headers: {
        'Authorization': `Bearer ${config.ACCESS_TOKEN}`,
        'Accept': 'application/json',
        'Content-Type': 'application/json'
      },
      muteHttpExceptions: true
    };
    
    if (data && (method === 'POST' || method === 'PUT')) {
      options.payload = JSON.stringify(data);
    }
    
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    
    // Handle token expiration
    if (responseCode === 401) {
      console.log('🔄 Token expired, attempting refresh...');
      if (refreshQuickBooksToken()) {
        // Retry with new token
        const newConfig = getQuickBooksConfig();
        options.headers.Authorization = `Bearer ${newConfig.ACCESS_TOKEN}`;
        const retryResponse = UrlFetchApp.fetch(url, options);
        return {
          success: retryResponse.getResponseCode() === 200,
          data: JSON.parse(retryResponse.getContentText()),
          responseCode: retryResponse.getResponseCode()
        };
      } else {
        throw new Error('Failed to refresh QuickBooks token');
      }
    }
    
    return {
      success: responseCode >= 200 && responseCode < 300,
      data: JSON.parse(response.getContentText()),
      responseCode: responseCode
    };
    
  } catch (error) {
    console.error('❌ QuickBooks API request failed:', error);
    return {
      success: false,
      error: error.message,
      responseCode: 0
    };
  }
}

// Customer management functions
function findOrCreateCustomer(customerData) {
  try {
    console.log('🔍 Searching for existing customer:', customerData.name);
    
    // Search for existing customer by name
    const searchResponse = makeQuickBooksRequest('/query?query=SELECT * FROM Customer WHERE DisplayName = \'' + 
      customerData.name.replace(/'/g, '\\\'') + '\'');
    
    if (searchResponse.success && searchResponse.data.QueryResponse && 
        searchResponse.data.QueryResponse.Customer && 
        searchResponse.data.QueryResponse.Customer.length > 0) {
      
      const existingCustomer = searchResponse.data.QueryResponse.Customer[0];
      console.log('✅ Found existing customer:', existingCustomer.Id);
      return existingCustomer;
    }
    
    // Create new customer
    console.log('➕ Creating new customer:', customerData.name);
    const newCustomer = {
      DisplayName: customerData.name,
      PrimaryEmailAddr: customerData.email ? { Address: customerData.email } : undefined,
      PrimaryPhone: customerData.phone ? { FreeFormNumber: customerData.phone } : undefined,
      BillAddr: customerData.address ? {
        Line1: customerData.address.split(',')[0] || customerData.address,
        City: customerData.address.split(',')[1] || '',
        CountrySubDivisionCode: customerData.address.split(',')[2] || '',
        PostalCode: customerData.address.split(',')[3] || ''
      } : undefined
    };
    
    const createResponse = makeQuickBooksRequest('/customer', 'POST', newCustomer);
    
    if (createResponse.success && createResponse.data.Customer) {
      console.log('✅ New customer created:', createResponse.data.Customer.Id);
      return createResponse.data.Customer;
    } else {
      throw new Error('Failed to create customer: ' + JSON.stringify(createResponse));
    }
    
  } catch (error) {
    console.error('❌ Customer search/create failed:', error);
    throw error;
  }
}

// Estimate creation function
function createQuickBooksEstimate(customerData, jobData, eventId) {
  try {
    console.log('📋 Creating QuickBooks estimate for:', customerData.name);
    
    // Find or create customer
    const customer = findOrCreateCustomer(customerData);
    
    // Extract amount from job notes (look for dollar amounts)
    const amount = extractAmountFromNotes(jobData.notes);
    
    // Build job description from form data
    const jobDescription = buildJobDescription(jobData);
    
    // Create estimate data
    const estimateData = {
      CustomerRef: { value: customer.Id },
      Line: [{
        Amount: amount,
        DetailType: 'SalesItemLineDetail',
        SalesItemLineDetail: {
          ItemRef: { value: '1' }, // Default item ID for services
          Qty: 1,
          UnitPrice: amount
        }
      }],
      DocNumber: `EST-${eventId}`,
      TxnDate: new Date().toISOString().split('T')[0],
      CustomerMemo: {
        Value: jobDescription
      },
      PrivateNote: `Event ID: ${eventId}\nForm Submission: ${new Date().toISOString()}`
    };
    
    // Add customer address if available
    if (customerData.address) {
      estimateData.BillAddr = {
        Line1: customerData.address.split(',')[0] || customerData.address,
        City: customerData.address.split(',')[1] || '',
        CountrySubDivisionCode: customerData.address.split(',')[2] || '',
        PostalCode: customerData.address.split(',')[3] || ''
      };
    }
    
    console.log('📤 Sending estimate data to QuickBooks:', estimateData);
    
    const response = makeQuickBooksRequest('/estimate', 'POST', estimateData);
    
    if (response.success && response.data.Estimate) {
      console.log('✅ Estimate created successfully:', response.data.Estimate.Id);
      
      // Update spreadsheet with QuickBooks info
      updateSpreadsheetWithQuickBooksInfo(eventId, {
        customerId: customer.Id,
        estimateId: response.data.Estimate.Id,
        amount: amount,
        status: 'Estimate Created'
      });
      
      return {
        success: true,
        customerId: customer.Id,
        estimateId: response.data.Estimate.Id,
        amount: amount,
        estimateNumber: response.data.Estimate.DocNumber
      };
    } else {
      throw new Error('Failed to create estimate: ' + JSON.stringify(response));
    }
    
  } catch (error) {
    console.error('❌ Estimate creation failed:', error);
    
    // Update spreadsheet with error
    updateSpreadsheetWithQuickBooksInfo(eventId, {
      status: 'Estimate Failed',
      error: error.message
    });
    
    throw error;
  }
}

// Helper function to extract amount from job notes
function extractAmountFromNotes(notes) {
  if (!notes) return 0;
  
  // Look for dollar amounts in various formats
  const amountPatterns = [
    /\$(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)/g,  // $1,000.00 or $1000.00
    /(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)\s*dollars?/gi,  // 1000.00 dollars
    /(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)\s*USD/gi,  // 1000.00 USD
    /amount[:\s]*\$?(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)/gi,  // amount: $1000.00
    /total[:\s]*\$?(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)/gi,  // total: $1000.00
    /price[:\s]*\$?(\d{1,3}(?:,\d{3})*(?:\.\d{2})?)/gi   // price: $1000.00
  ];
  
  let highestAmount = 0;
  
  amountPatterns.forEach(pattern => {
    const matches = notes.match(pattern);
    if (matches) {
      matches.forEach(match => {
        // Extract the numeric part
        const numericMatch = match.match(/\d{1,3}(?:,\d{3})*(?:\.\d{2})?/);
        if (numericMatch) {
          const amount = parseFloat(numericMatch[0].replace(/,/g, ''));
          if (amount > highestAmount) {
            highestAmount = amount;
          }
        }
      });
    }
  });
  
  console.log('💰 Extracted amount from notes:', highestAmount);
  return highestAmount;
}

// Build comprehensive job description from form data
function buildJobDescription(jobData) {
  const description = [];
  
  // Basic job info
  if (jobData.notes) {
    description.push(`JOB NOTES: ${jobData.notes}`);
  }
  
  // Specific details
  if (jobData.backsplash) {
    description.push(`Backsplash: ${jobData.backsplash}`);
  }
  
  if (jobData.removal) {
    description.push(`Removal of existing: ${jobData.removal}`);
  }
  
  if (jobData.sink) {
    description.push(`Sink: ${jobData.sink}`);
  }
  
  if (jobData.firstFloor) {
    description.push(`First floor: ${jobData.firstFloor}`);
  }
  
  // Add standard terms and conditions (from your invoice example)
  description.push('');
  description.push('TERMS AND CONDITIONS:');
  description.push('• Removal of old tops can be provided for extra fees (No Plumbing work is included before or after installation)');
  description.push('• Measurements may change based on accurate measurements taken during template or in case steel brackets needed');
  description.push('• Deposit due before fabrication preferably on measurements (convenience fee for all CC payments) and the balance upon completion of install');
  description.push('• Products bought through Alma Granite do not come with any accessories');
  description.push('• No seams are invisible. Seams will be seen and felt. FINAL SEAM LOCATION IS AT THE DISCRETION OF ALMA GRANITE TEAM');
  description.push('• Due to light deflection, you could notice difference in color between counter and Full backsplash');
  description.push('• Alma Granite DOES NOT perform finish work (trim, drywall, etc.)');
  description.push('• Joints between stone and other materials shall be 3/16", with a tolerance of 1/16"');
  
  return description.join('\n');
}

// Update spreadsheet with QuickBooks information
function updateSpreadsheetWithQuickBooksInfo(eventId, quickbooksInfo) {
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getActiveSheet();
    const headers = getHeaders_(sheet);
    
    // Find the row with this event ID
    const eventIdCol = findHeader_(headers, HEADER_PATTERNS.eventId);
    if (eventIdCol < 0) return;
    
    const lastRow = sheet.getLastRow();
    for (let r = 2; r <= lastRow; r++) {
      const cellEventId = String(sheet.getRange(r, eventIdCol + 1).getValue());
      if (cellEventId === eventId) {
        
        // Add QuickBooks columns if they don't exist
        const qbColumns = [
          'QuickBooks Customer ID',
          'QuickBooks Estimate ID', 
          'QuickBooks Amount',
          'QuickBooks Status',
          'QuickBooks Error'
        ];
        
        qbColumns.forEach((colName, index) => {
          const colIndex = headers.indexOf(colName);
          if (colIndex < 0) {
            // Add new column
            headers.push(colName);
            sheet.getRange(1, headers.length, lastRow, 1).setValues(
              Array(lastRow).fill([colName === colName ? '' : ''])
            );
          }
        });
        
        // Update the row with QuickBooks info
        const qbCustomerIdCol = headers.indexOf('QuickBooks Customer ID');
        const qbEstimateIdCol = headers.indexOf('QuickBooks Estimate ID');
        const qbAmountCol = headers.indexOf('QuickBooks Amount');
        const qbStatusCol = headers.indexOf('QuickBooks Status');
        const qbErrorCol = headers.indexOf('QuickBooks Error');
        
        if (qbCustomerIdCol >= 0 && quickbooksInfo.customerId) {
          sheet.getRange(r, qbCustomerIdCol + 1).setValue(quickbooksInfo.customerId);
        }
        if (qbEstimateIdCol >= 0 && quickbooksInfo.estimateId) {
          sheet.getRange(r, qbEstimateIdCol + 1).setValue(quickbooksInfo.estimateId);
        }
        if (qbAmountCol >= 0 && quickbooksInfo.amount) {
          sheet.getRange(r, qbAmountCol + 1).setValue(quickbooksInfo.amount);
        }
        if (qbStatusCol >= 0 && quickbooksInfo.status) {
          sheet.getRange(r, qbStatusCol + 1).setValue(quickbooksInfo.status);
        }
        if (qbErrorCol >= 0 && quickbooksInfo.error) {
          sheet.getRange(r, qbErrorCol + 1).setValue(quickbooksInfo.error);
        }
        
        console.log('✅ Spreadsheet updated with QuickBooks info');
        return;
      }
    }
    
    console.log('⚠️ Event ID not found in spreadsheet:', eventId);
    
  } catch (error) {
    console.error('❌ Failed to update spreadsheet:', error);
  }
}

// Main function to process form submission and create QuickBooks estimate
function processFormSubmissionForQuickBooks(formData) {
  try {
    console.log('🚀 Processing form submission for QuickBooks:', formData);
    
    // Extract customer data
    const customerData = {
      name: formData.name,
      address: formData.address,
      phone: formData.phone,
      email: formData.email
    };
    
    // Extract job data
    const jobData = {
      notes: formData.notes,
      backsplash: formData.backsplash,
      removal: formData.removal,
      sink: formData.sink,
      firstFloor: formData.firstFloor
    };
    
    // Validate required data
    if (!customerData.name || !customerData.address) {
      throw new Error('Customer name and address are required');
    }
    
    // Create QuickBooks estimate
    const result = createQuickBooksEstimate(customerData, jobData, formData.eventId);
    
    console.log('✅ QuickBooks processing completed:', result);
    return result;
    
  } catch (error) {
    console.error('❌ QuickBooks processing failed:', error);
    throw error;
  }
}

// QuickBooks setup and configuration functions
function setupQuickBooksIntegration() {
  const ui = SpreadsheetApp.getUi();
  
  const response = ui.alert(
    'QuickBooks Integration Setup',
    'Your QuickBooks credentials are already configured!\n\n' +
    'Next steps:\n\n' +
    '1. Set REDIRECT_URI in Script Properties to your web app URL\n' +
    '2. Run getQuickBooksAuthUrl() to get authorization URL\n' +
    '3. Complete OAuth flow\n\n' +
    'Do you want to proceed with setup?',
    ui.ButtonSet.YES_NO
  );
  
  if (response === ui.ButtonSet.YES) {
    const configResponse = ui.prompt(
      'QuickBooks Redirect URI',
      'Enter your Google Apps Script Web App URL (e.g., https://script.google.com/macros/s/.../exec):',
      ui.ButtonSet.OK_CANCEL
    );
    
    if (configResponse.getSelectedButton() === ui.ButtonSet.OK) {
      const redirectUri = configResponse.getResponseText().trim();
      
      if (redirectUri) {
        // Store redirect URI
        setQuickBooksConfig({
          REDIRECT_URI: redirectUri
        });
        
        ui.alert(
          'Redirect URI Saved',
          'Next steps:\n\n' +
          '1. Run getQuickBooksAuthUrl() to get authorization URL\n' +
          '2. Open the URL in your browser\n' +
          '3. Authorize your QuickBooks app\n' +
          '4. Copy the authorization code and realm ID\n' +
          '5. Run handleQuickBooksCallback(code, realmId, state)\n\n' +
          'Check the console for the authorization URL.',
          ui.ButtonSet.OK
        );
        
        console.log('📋 QuickBooks setup instructions:');
        console.log('1. Run getQuickBooksAuthUrl() to get authorization URL');
        console.log('2. Open the URL in your browser');
        console.log('3. Authorize your QuickBooks app');
        console.log('4. Copy the authorization code and realm ID');
        console.log('5. Run handleQuickBooksCallback(code, realmId, state)');
      }
    }
  }
}

// Test functions
function testQuickBooksConnection() {
  try {
    const config = getQuickBooksConfig();
    console.log('🔍 QuickBooks Configuration:', config);
    
    if (!config.ACCESS_TOKEN) {
      console.log('❌ No access token - need to complete OAuth');
      return false;
    }
    
    // Test API connection
    const response = makeQuickBooksRequest('/companyinfo/' + config.REALM_ID);
    
    if (response.success) {
      console.log('✅ QuickBooks connection successful');
      console.log('Company Info:', response.data);
      return true;
    } else {
      console.log('❌ QuickBooks connection failed:', response);
      return false;
    }
    
  } catch (error) {
    console.error('❌ QuickBooks connection test failed:', error);
    return false;
  }
}

function testCustomerCreation() {
  try {
    const testCustomer = {
      name: 'Test Customer',
      address: '123 Test St, Test City, OH 12345',
      phone: '+15551234567',
      email: 'test@example.com'
    };
    
    const testJob = {
      notes: 'Test kitchen counter installation - $1,500.00',
      backsplash: 'Full height white quartz',
      removal: 'Remove existing laminate countertops',
      sink: 'Undermount stainless steel sink',
      firstFloor: 'Yes'
    };
    
    console.log('🧪 Testing customer creation and estimate generation...');
    
    const result = createQuickBooksEstimate(testCustomer, testJob, 'TEST-001');
    
    console.log('✅ Test completed successfully:', result);
    return result;
    
  } catch (error) {
    console.error('❌ Test failed:', error);
    return false;
  }
}

// Add QuickBooks menu to existing menu system
function addQuickBooksMenu() {
  const ui = SpreadsheetApp.getUi();
  
  ui.createMenu('QuickBooks')
    .addItem('Setup Integration', 'setupQuickBooksIntegration')
    .addItem('Test Connection', 'testQuickBooksConnection')
    .addItem('Test Customer Creation', 'testCustomerCreation')
    .addSeparator()
    .addItem('Get Auth URL', 'getQuickBooksAuthUrl')
    .addToUi();
}

// Initialize QuickBooks integration when script loads
function initializeQuickBooks() {
  // Add QuickBooks menu
  addQuickBooksMenu();
  
  // Check if QuickBooks is configured
  const config = getQuickBooksConfig();
  if (config.REDIRECT_URI && config.ACCESS_TOKEN) {
    console.log('✅ QuickBooks integration ready');
  } else {
    console.log('⚠️ QuickBooks integration needs setup - run setupQuickBooksIntegration()');
  }
}

// Call this function to initialize
initializeQuickBooks();

/**** ===================== SHEET HELPERS ===================== ****/
function ensureColumns_(sheet) {
  const headers = getHeaders_(sheet);
  let changed = false;
  REQUIRED_COLUMNS.forEach(({key,label}) => {
    if (findHeader_(headers, HEADER_PATTERNS[key]) < 0) {
      headers.push(label);
      changed = true;
    }
  });
  if (changed) sheet.getRange(1,1,1,headers.length).setValues([headers]);
}

function getHeaders_(sheet) {
  const lastCol = sheet.getLastColumn() || 1;
  const headers = sheet.getRange(1,1,1,lastCol).getValues()[0];
  return headers.map(h => String(h || '').trim());
}

function findHeader_(headers, regexList) {
  for (let i=0;i<headers.length;i++){
    const h = headers[i];
    for (const re of regexList) if (re.test(h)) return i;
  }
  return -1;
}

function safeWriteCell_(sheet, row, colIndex0, value) {
  if (colIndex0 < 0) return;
  sheet.getRange(row, colIndex0 + 1).setValue(value);
}

function extractRowData_({ headers, rowValues }) {
  const pick = (key) => {
    const idx = findHeader_(headers, HEADER_PATTERNS[key]);
    return idx >= 0 ? String(rowValues[idx] || '').toString().trim() : '';
  };
  return {
    name:        pick('name'),
    address:     pick('address'),
    phone:       pick('phone'),
    email:       pick('email'),
    notes:       pick('notes'),
    backsplash:  pick('backsplash'),
    removal:     pick('removal'),
    sink:        pick('sink'),
    firstFloor:  pick('firstFloor'),
    attachments: pick('attachments'),
  };
}

function validateRowInputs_({ sheet, row, headers, name, address, phone, email }) {
  const missing = [];
  const yellow = '#fff3b0';

  const mark = (key) => {
    const idx = findHeader_(headers, HEADER_PATTERNS[key]);
    if (idx >= 0) sheet.getRange(row, idx+1).setBackground(yellow);
  };

  // Required: Name, Address, and (Phone OR Email)
  if (!name)    { missing.push('Name');    mark('name'); }
  if (!address) { missing.push('Address'); mark('address'); }
  if (!phone && !email) { missing.push('Phone or Email'); mark('phone'); mark('email'); }

  return { ok: missing.length === 0, message: missing.join(', ') };
}
