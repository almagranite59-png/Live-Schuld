/**** ===================== CONFIG (YOUR REAL IDs) ===================== ****/
const SPREADSHEET_ID   = '1FlTn2J1gFau6uiiN_7hG-yXc4SNZM2cKDc6uaKUJneU'; // LIVE sheet
const PARENT_FOLDER_ID = '1et8R5E2jE08BEh1DqAXMi9Hg9-AS_iQs';             // Drive parent folder
// Measurements calendar (where events are created):
const CALENDAR_ID      = 'cc0bb01e50c7780c6f388a10d12b3a0864550704f3fa8772dc7cfbc0fdd9d43e@group.calendar.google.com';
const TZ               = 'America/New_York';

// Web App Deployment URL - UPDATE THIS WHEN DEPLOYING NEW VERSIONS
const WEB_APP_URL      = 'https://script.google.com/macros/s/AKfycbz2znidzD1XCZlGB-F8X9EzdI1Cr7qT_JtJSQgoXG2xDtWGSHEoRqhT94ZVG-1kn9Aa/exec';

const DEFAULT_START_HOUR   = 9;
const DEFAULT_START_MINUTE = 0;
const DEFAULT_DURATION_MIN = 120;

const ETA_PADDING_MIN = 10; // add buffer to ETA
const DUP_WINDOW_MIN  = 5;  // block re-sends within N minutes

/**** ===================== HEADERS (flex regex) ===================== ****/
const HEADER_PATTERNS = {
  // inputs
  name:        [/^customer\s*name/i, /^name$/i],
  address:     [/^address/i],
  phone:       [/^phone/i, /phone\s*number/i],
  email:       [/^email/i],
  notes:       [/^notes/i, /^job\s*(details|description|notes)/i],
  backsplash:  [/backsplash/i],
  removal:     [/removal/i, /remove existing/i],
  sink:        [/^is a sink needed/i, /^sink/i],
  firstFloor:  [/^this job is a first fl/i, /^first\s*floor/i],
  attachments: [/^upload\s*pictures.*pdf.*hand\s*drawing/i], // your long column name

  // outputs we write
  eventId:     [/^event\s*id/i],
  eventLink:   [/^event\s*link/i],
  folderLink:  [/^folder\s*link/i, /^google\s*drive\s*link/i],
  onTheWay:    [/^on\s*the\s*way\s*link/i],
  repliesOwner:[/^repl(?:y|ies)\s*owner/i],
  sentStatus:  [/^sent\s*status/i, /^sms\s*status/i],
  lastSentIso: [/^last\s*sent\s*iso/i],
  status:      [/^status/i],
  error:       [/^error/i],
};

const REQUIRED_COLUMNS = [
  { key: 'eventId',     label: 'Event ID' },
  { key: 'eventLink',   label: 'Event Link' },
  { key: 'folderLink',  label: 'Google Drive Link' },
  { key: 'onTheWay',    label: 'On The Way Link' },
  { key: 'repliesOwner',label: 'Replies Owner' },
  { key: 'sentStatus',  label: 'Sent Status' },
  { key: 'lastSentIso', label: 'Last Sent ISO' },
  { key: 'status',      label: 'Status' },
  { key: 'error',       label: 'Error' },
];

/**** ===================== MENUS ===================== ****/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Calendar & Drive')
      .addItem('Process selected row', 'processSelectedRow')
      .addItem('Install trigger (On form submit)', 'installTrigger')
      .addToUi();

  SpreadsheetApp.getUi()
    .createMenu('Messaging')
      .addItem('Create/Update "On the way" link (selected row)', 'createOrUpdateOnTheWayLinkForRow')
      .addItem('Show Web App URL', 'showWebAppUrl_')
      .addToUi();

  SpreadsheetApp.getUi()
    .createMenu('Diagnostics')
      .addItem('Quick self-check', 'runDiagnostics_')
      .addItem('Test Twilio SMS', 'testTwilioSms_')
      .addItem('Test Phone Normalization', 'testPhoneNormalization_')
      .addItem('Debug Row Data Lookup', 'debugRowDataLookup_')
      .addItem('Test Customer Phone Lookup', 'testCustomerPhoneLookup_')
      .addItem('Test Nearby Measurements', 'testNearbyMeasurements_')
      .addToUi();
}

/**** ===================== CORE FLOW ===================== ****/
function processSelectedRow() {
  const sheet = SpreadsheetApp.getActive().getActiveSheet();
  ensureColumns_(sheet);
  const row = sheet.getActiveCell().getRow();
  if (row === 1) throw new Error('Select a data row (not the header).');

  const headers = getHeaders_(sheet);
  const rowValues = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
  const data = extractRowData_({ headers, rowValues });

  const validation = validateRowInputs_({ sheet, row, headers, ...data });
  if (!validation.ok) throw new Error('Missing required fields. Highlighted in yellow. ' + validation.message);

  const result = createAssets_({ data });
  writeBack_({ sheet, row, headers, result });
}

function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onFormSubmit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(SPREADSHEET_ID).onFormSubmit().create();
  SpreadsheetApp.getActive().toast('Trigger installed ✔');
}

function onFormSubmit(e) {
  try {
    const sheet = e.range.getSheet();
    ensureColumns_(sheet);

    const row = e.range.getRow();
    const headers = getHeaders_(sheet);
    const rowValues = sheet.getRange(row, 1, 1, headers.length).getValues()[0];
    const data = extractRowData_({ headers, rowValues });

    const validation = validateRowInputs_({ sheet, row, headers, ...data });
    if (!validation.ok) return;

    const result = createAssets_({ data, submissionTimestamp: new Date() });
    writeBack_({ sheet, row, headers, result });
    
    // NEW: Create QuickBooks estimate
    try {
      console.log('🚀 Creating QuickBooks estimate for form submission');
      const quickbooksResult = processFormSubmissionForQuickBooks({
        ...data,
        eventId: result.eventId
      });
      
      console.log('✅ QuickBooks estimate created:', quickbooksResult);
      
      // Update spreadsheet with QuickBooks info
      updateSpreadsheetWithQuickBooksInfo(result.eventId, {
        customerId: quickbooksResult.customerId,
        estimateId: quickbooksResult.estimateId,
        amount: quickbooksResult.amount,
        status: 'Estimate Created'
      });
      
    } catch (qbError) {
      console.error('❌ QuickBooks estimate creation failed:', qbError);
      
      // Update spreadsheet with QuickBooks error
      updateSpreadsheetWithQuickBooksInfo(result.eventId, {
        status: 'Estimate Failed',
        error: qbError.message
      });
      
      // Don't fail the entire form submission - just log the QuickBooks error
    }
  } catch (err) {
    const sheet = e && e.range ? e.range.getSheet() : SpreadsheetApp.getActiveSheet();
    const row = e && e.range ? e.range.getRow() : null;
    if (row) {
      const headers = getHeaders_(sheet);
      safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.status), '❌ Failed');
      safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.error), String(err));
    }
    throw err;
  }
}

/**** ===================== CREATE EVENT + FOLDER + ATTACHMENTS ===================== ****/
function createAssets_({ data, submissionTimestamp = null }) {
  const { name, address, phone, email, notes, backsplash, removal, sink, firstFloor, attachments } = data;

  // Normalize address (server-side) using your MAPS_API_KEY
  const norm = normalizeAddress_(address);
  const canonicalAddress = norm.formatted || address;
  const shortAddr   = norm.shortStreet || getShortStreet_(address);

  // Schedule for TOMORROW
  const now = submissionTimestamp || new Date();
  const start = new Date(now);
  start.setDate(start.getDate() + 1);
  start.setHours(DEFAULT_START_HOUR, DEFAULT_START_MINUTE, 0, 0);
  const end = new Date(start.getTime() + DEFAULT_DURATION_MIN * 60000);

  // Title: First Last — 123 Maple St — Month YYYY
  const prettyMonth = Utilities.formatDate(now, TZ, 'MMMM yyyy');
  const displayName = `${name} — ${shortAddr} — ${prettyMonth}`;

  // Create Drive folder
  const parent = getFolderByIdOrUrl_(PARENT_FOLDER_ID);
  const folder = parent.createFolder(displayName);

  // Copy attachments (images/PDF) into the folder
  const urlsFromCell = normalizeAttachmentUrls_(attachments);
  const copied = copyAttachmentsIntoFolder_(urlsFromCell, folder, displayName); // {count, names}

  // Nearby measurements (next 2 weeks)
  // Look from today forward to get full 2-week window, excluding current event
  const today = new Date(now);
  today.setHours(0, 0, 0, 0); // Start of today
  console.log(`🔍 Creating nearby measurements for: ${name} at ${canonicalAddress}`);
  console.log(`🔍 Looking from ${today.toDateString()} for next 14 days`);
  
  let near3 = []; // Declare outside try-catch so it's available throughout the function
  
  try {
    near3 = computeNearestMeasurements_(canonicalAddress, today, 14, 3, name); // Pass customer name to exclude
    console.log(`🔍 Nearby measurements result:`, near3);
    
    if (!near3 || near3.length === 0) {
      console.log(`⚠️ No nearby measurements found. This might indicate an error.`);
      console.log(`⚠️ Check if MAPS_API_KEY is set and calendar ID is correct.`);
    }
  } catch (error) {
    console.error(`❌ Error computing nearby measurements:`, error);
    console.error(`❌ This will prevent nearby measurements from being added to the event.`);
    near3 = []; // Set to empty array so event creation continues
  }

  // Description (clean, spaced)
  const description = buildEventDescription_({
    name, address: canonicalAddress, phone, email, notes, folderUrl: folder.getUrl(),
    backsplash, removal, sink, firstFloor,
    attachmentsCopied: copied,
    nearbyList: near3
  });

  // Create calendar event on Measurements calendar
  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  if (!cal) throw new Error('Measurements calendar not found. Check CALENDAR_ID.');
  const ev  = cal.createEvent(displayName, start, end, { description, location: canonicalAddress });

  // Web URL (Calendar web)
  const eventUrl = makeEventUrl_(CALENDAR_ID, ev.getId());

  // Auto-generate "On the way" link
  const eventId = ev.getId();
  const token = getSecret_('SECRET_TOKEN', null);
  const q = [`eid=${encodeURIComponent(eventId)}`];
  if (token) q.push(`token=${encodeURIComponent(token)}`);
  const onTheWayUrl = `${WEB_APP_URL}?${q.join('&')}`;

  // Add "On the way" link to calendar event description
  const markerStartInvis = '\u2063OTW-START\u2063'; // invisible
  const markerEndInvis   = '\u2063OTW-END\u2063';
  const labelLine = '🚗 On the way / En camino';
  const clickLine = `👉 ${onTheWayUrl}`;
  const block = [markerStartInvis, labelLine, clickLine, markerEndInvis].join('\n');

  // Prepend the "On the way" block to the description
  const finalDescription = (block + '\n\n' + description).trim();
  ev.setDescription(finalDescription);

  return {
    eventId: eventId,
    eventLink: eventUrl,
    folderLink: folder.getUrl(),
    onTheWayLink: onTheWayUrl,
    status: '✅ Created'
  };
}

/**** ===================== DESCRIPTION BUILDER ===================== ****/
function buildEventDescription_({ name, address, phone, email, notes, folderUrl, backsplash, removal, sink, firstFloor, attachmentsCopied, nearbyList }) {
  const out = [];

  if (notes) out.push('JOB NOTES', notes, '');

  const details = [];
  if (backsplash) details.push(`Backsplash: ${backsplash}`);
  if (removal)    details.push(`Removal of existing: ${removal}`);
  if (sink)       details.push(`Sink: ${sink}`);
  if (firstFloor) details.push(`First floor: ${firstFloor}`);
  if (details.length) out.push('DETAILS', details.join('\n'), '');

  const contact = [];
  if (address) contact.push(`Address: ${address}`);
  if (phone)   contact.push(`Phone: ${phone}`);
  if (email)   contact.push(`Email: ${email}`);
  if (contact.length) out.push('CONTACT', contact.join('\n'), '');

  if (folderUrl) {
    out.push('📁 CUSTOMER FOLDER (DRIVE)');
    out.push(folderUrl);
    
    // Get actual file count from the folder
    try {
      const folderId = folder.getId();
      const folderFiles = DriveApp.getFolderById(folderId).getFiles();
      let fileCount = 0;
      while (folderFiles.hasNext()) {
        folderFiles.next();
        fileCount++;
      }
      out.push(`📊 Files in folder: ${fileCount} files`);
    } catch (e) {
      // Fallback to copied files count if folder access fails
      if (attachmentsCopied && attachmentsCopied.count) {
        out.push(`📊 Files copied: ${attachmentsCopied.count} files`);
      }
    }
    
    out.push('(This is NOT the ETA link / Este NO es el enlace de ETA)', '');
  }

  if (nearbyList && nearbyList.length) {
    console.log(`📝 Adding ${nearbyList.length} nearby measurements to description`);
    out.push('NEARBY MEASUREMENTS (next 2 weeks)');
    out.push('═══════════════════════════════════════════════════════════════════════════════');
    nearbyList.forEach((measurement, index) => {
      // Split the measurement into lines and format each one
      const lines = measurement.split('\n').filter(line => line.trim() !== '');
      lines.forEach(line => out.push(line));
      // Add separator between measurements (except for the last one)
      if (index < nearbyList.length - 1) {
        out.push('─────────────────────────────────────────────────────────────────────────────');
      }
    });
    out.push('');
  } else {
    console.log(`⚠️ No nearby measurements to add. nearbyList:`, nearbyList);
    // Always add the section header even if empty, so we can see what's happening
    out.push('NEARBY MEASUREMENTS (next 2 weeks)');
    out.push('═══════════════════════════════════════════════════════════════════════════════');
    out.push('No nearby measurements found in the next 2 weeks.');
    out.push('This could indicate:');
    out.push('- No other events scheduled');
    out.push('- Maps API key missing');
    out.push('- Calendar access issue');
    out.push('- Address geocoding failed');
    out.push('');
  }

  return out.join('\n');
}

/**** ===================== "ON THE WAY" LINK ===================== ****/
function createOrUpdateOnTheWayLinkForRow() {
  const sheet = SpreadsheetApp.getActiveSheet();
  ensureColumns_(sheet);

  const headers = getHeaders_(sheet);
  const row = sheet.getActiveCell().getRow();
  if (row === 1) throw new Error('Select a data row.');

  const get = (pat) => {
    const i = findHeader_(headers, pat);
    return i >= 0 ? String(sheet.getRange(row, i + 1).getValue()).trim() : '';
  };

  const eventId = get(HEADER_PATTERNS.eventId);
  if (!eventId) throw new Error('Missing Event ID.');

  // Short launch URL: only eventId; server will look up address/phone/eventLink
  const token = getSecret_('SECRET_TOKEN', null);
  const q = [`eid=${encodeURIComponent(eventId)}`];
  if (token) q.push(`token=${encodeURIComponent(token)}`);
  const launchUrl = `${WEB_APP_URL}?${q.join('&')}`;

  const markerStartVis   = '--- On The Way ---';   // legacy visible
  const markerEndVis     = '--- End On The Way ---';
  const markerStartInvis = '\u2063OTW-START\u2063'; // invisible
  const markerEndInvis   = '\u2063OTW-END\u2063';

  const labelLine = '🚗 On the way / En camino';
  const clickLine = `👉 ${launchUrl}`;
  const block = [markerStartInvis, labelLine, clickLine, markerEndInvis].join('\n');

  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  const ev  = cal.getEventById(eventId);
  if (!ev) throw new Error('Event not found.');

  let desc = ev.getDescription() || '';
  desc = stripOldOtwBlocks_(desc, markerStartVis, markerEndVis, markerStartInvis, markerEndInvis).trim();
  ev.setDescription((block + '\n\n' + (desc ? desc : '')).trim());

  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.onTheWay), launchUrl);
  SpreadsheetApp.getActive().toast('"On the way" link updated ✔');
}

function showWebAppUrl_() {
  const url = ScriptApp.getService().getUrl() || '(Deploy first: Deploy → New deployment → Web app)';
  SpreadsheetApp.getUi().alert('Web App URL', url, SpreadsheetApp.getUi().ButtonSet.OK);
}

// Debug function to test nearby measurements
function testNearbyMeasurements_() {
  try {
    console.log('🧪 Testing nearby measurements function...');
    
    // Test with a sample address
    const testAddress = '123 Main St, New York, NY';
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    console.log(`🧪 Test parameters: address="${testAddress}", startDate=${today.toDateString()}, daysForward=14, takeN=3`);
    
    const result = computeNearestMeasurements_(testAddress, today, 14, 3, 'Test Customer');
    
    console.log('🧪 Test result:', result);
    
    if (result && result.length > 0) {
      console.log('✅ Test successful - found nearby measurements');
      SpreadsheetApp.getUi().alert('Test Successful', `Found ${result.length} nearby measurements:\n\n${result.join('\n\n')}`, SpreadsheetApp.getUi().ButtonSet.OK);
    } else {
      console.log('⚠️ Test completed but no nearby measurements found');
      SpreadsheetApp.getUi().alert('Test Completed', 'No nearby measurements found. Check console logs for details.', SpreadsheetApp.getUi().ButtonSet.OK);
    }
    
  } catch (error) {
    console.error('❌ Test failed:', error);
    SpreadsheetApp.getUi().alert('Test Failed', `Error: ${error.message}`, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

// Function to get nearby measurements for the web app
function getNearbyMeasurementsForWebApp(eventId, address) {
  try {
    console.log('🌐 getNearbyMeasurementsForWebApp called with:', { eventId, address });
    
    if (!eventId || !address) {
      console.log('❌ Missing required parameters');
      return [];
    }
    
    // Get customer name from the event ID to exclude from nearby measurements
    let customerName = null;
    try {
      const cal = CalendarApp.getCalendarById(CALENDAR_ID);
      const event = cal.getEventById(eventId);
      if (event) {
        const title = event.getTitle();
        customerName = title.split('—')[0].trim();
        console.log('🔍 Customer name extracted from event:', customerName);
      }
    } catch (e) {
      console.warn('Could not extract customer name from event:', e);
    }
    
    // Calculate nearby measurements
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    console.log(`🔍 Computing nearby measurements for: ${address} from ${today.toDateString()}`);
    const nearbyMeasurements = computeNearestMeasurements_(address, today, 14, 3, customerName);
    
    console.log(`✅ Found ${nearbyMeasurements.length} nearby measurements`);
    return nearbyMeasurements;
    
  } catch (error) {
    console.error('❌ Error in getNearbyMeasurementsForWebApp:', error);
    return [];
  }
}

/**** ===================== WEB APP (Confirm + Send + Replies) ===================== ****/
function doGet(e) {
  try {
    console.log('🌐 doGet - Starting web app request');
    console.log('Parameters received:', e ? e.parameter : 'No parameters');
    console.log('New deployment test - version 2.0');
    
    // Optional token check (if SECRET_TOKEN is set)
    const tokenProp = getSecret_('SECRET_TOKEN', null);
    const reqToken = (e.parameter.token || '').trim();
    
    if (tokenProp && reqToken !== tokenProp) {
      console.log('❌ Authorization failed');
      return HtmlService.createHtmlOutput('<h3>🚫 Unauthorized Access</h3>');
    }

    // Get the HTML template
    const template = HtmlService.createTemplateFromFile('on_the_way_page');
    
    // Lookup customer data by Event ID (simplified approach)
    let eventId, addr, cust, eventLink;
    
    if (e.parameter.eid) {
      console.log('🔍 Looking up data for Event ID:', e.parameter.eid);
      eventId = e.parameter.eid.trim();
      
      // For testing purposes, allow "test" event ID to show the form
      if (eventId === 'test') {
        console.log('🧪 Test mode - using dummy data');
        addr = 'Test Address, Test City, Test State 12345';
        cust = '+15551234567';
        eventLink = '';
      } else {
        const rowData = getRowDataByEventId_(eventId);
        if (!rowData) {
          console.log('❌ No customer data found for Event ID');
          return HtmlService.createHtmlOutput('<h3>❌ Customer Not Found</h3><p>Event ID not found in spreadsheet.</p>');
        }
        
        addr = rowData.address;
        cust = rowData.phone;
        eventLink = rowData.eventLink || '';
        console.log('✅ Customer data found:', { addr, cust, eventLink });
      }
      // Optional overrides via URL for testing
      if (e.parameter.cust) {
        const overrideCust = normalizePhone_(e.parameter.cust);
        if (overrideCust) {
          cust = overrideCust;
          console.log('🔧 Overriding customer phone via URL param:', cust);
        }
      }
      if (e.parameter.addr) {
        addr = e.parameter.addr;
        console.log('🔧 Overriding address via URL param:', addr);
      }
    } else {
      console.log('❌ No Event ID parameter provided');
      return HtmlService.createHtmlOutput('<h3>❌ Missing Event ID</h3><p>No event ID parameter found.</p>');
    }

    // Set template parameters
    template.params = {
      eventId: eventId,
      addr: addr,
      cust: cust,
      eventLink: eventLink
    };
    
    console.log('✅ Template parameters set, rendering page');
    return template.evaluate()
      .setTitle('Send ETA to Customer')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
      
  } catch (error) {
    console.error('❌ doGet error:', error);
    return HtmlService.createHtmlOutput(`<h3>❌ Server Error</h3><p>Error: ${error.message}</p>`);
  }
}

function doPost(e) {
  try {
    console.log('📨 doPost - Processing form submission');
    console.log('Raw parameters received:', e ? e.parameter : 'No parameters');
    
    const params = e.parameter || {};
    
    // *** IMPROVED TWILIO WEBHOOK DETECTION ***
    // Check if this is a Twilio webhook by looking for From, To, Body fields
    if (params.From && params.To && params.Body) {
      console.log('📞 Detected Twilio webhook - routing to SMS handler');
      return handleTwilioInbound_(params);
    }
    
    // 1) Twilio delivery status callbacks
    // These include MessageStatus (delivered, failed, undelivered, queued, sent, etc.)
    if (params.MessageStatus || params.SmsStatus) {
      console.log('📊 Routing to Twilio delivery status handler');
      return handleTwilioStatusCallback_(params);
    }
    
    // Otherwise, process as ETA form submission
    console.log('🚗 Processing ETA form submission');
    
    // Extract and validate form data
    const eventId = (params.eventId || '').trim();
    const addr = (params.addr || '').trim();
    const custPhone = normalizePhone_(params.cust || '');
    const ownerName = (params.ownerName || '').trim();
    const ownerPhone = normalizePhone_(params.ownerPhone || '');
    const ownerEmail = (params.ownerEmail || '').trim();
    const originLat = Number(params.originLat || '');
    const originLng = Number(params.originLng || '');
    const eventLink = (params.eventLink || '').trim();

    console.log('📋 Form data extracted:', {
      eventId, addr, custPhone, ownerName, ownerPhone, ownerEmail, eventLink
    });

    // Validation
    const errors = [];
    if (!eventId) errors.push('Event ID');
    if (!addr) errors.push('Address');
    if (!custPhone) errors.push('Customer phone');
    if (!ownerName) errors.push('Your name');
    if (!ownerPhone) errors.push('Your phone');
    
    if (errors.length > 0) {
      const errorMsg = `Missing required fields: ${errors.join(', ')}`;
      console.log('❌ Validation failed:', errorMsg);
      return createJsonResponse_({ ok: false, error: errorMsg });
    }

    // Check for recent duplicate sends
    const lastSentIso = getLastSentIsoByEventId_(eventId);
    if (lastSentIso && wasSentRecentlyIso_(lastSentIso, DUP_WINDOW_MIN)) {
      const errorMsg = `ETA already sent within ${DUP_WINDOW_MIN} minutes. Please wait before sending again.`;
      console.log('⏰ Duplicate send blocked:', errorMsg);
      return createJsonResponse_({ ok: false, error: errorMsg });
    }

    // Compute ETA using Maps if origin provided; otherwise fallback to fixed padding
    let etaMinutes = ETA_PADDING_MIN;
    try {
      if (!isNaN(originLat) && !isNaN(originLng) && addr) {
        const origin = `${originLat},${originLng}`;
        const directions = Maps.newDirectionFinder()
          .setOrigin(origin)
          .setDestination(addr)
          .setMode(Maps.DirectionFinder.Mode.DRIVING)
          .getDirections();
        const route = directions?.routes?.[0];
        const leg = route?.legs?.[0];
        if (leg?.duration?.value) {
          const driveMin = Math.ceil((Number(leg.duration.value) || 0) / 60);
          etaMinutes = driveMin + ETA_PADDING_MIN; // add padding
        }
      }
    } catch (e2) {
      console.warn('ETA maps computation failed, using fixed padding', e2);
    }
    const etaText = `${etaMinutes} min`;
    console.log('⏱ ETA calculated:', etaText);

    // Send SMS to customer
    const smsMessage = buildProfessionalEtaMessage_({
      etaText,
      address: addr,
      ownerName,
      includeSafety: true
    });
    console.log('📱 Sending SMS to customer:', custPhone);
    
    let smsSuccess = false;
    if (eventId === 'test') {
      console.log('🧪 Test mode detected in doPost - skipping Twilio send');
      smsSuccess = true;
    } else {
      smsSuccess = sendTwilioSms_(custPhone, smsMessage);
    }
    console.log('📱 SMS result:', smsSuccess ? 'Success' : 'Failed');

    // Update reply routing for customer responses
    upsertRouting_(custPhone, { ownerName, ownerPhone, ownerEmail, eventId, eventLink });

    // Update calendar event with installer info
    updateCalendarWithOwner_(eventId, ownerName, ownerPhone);

    // Send email notification
    sendEmailNotification_(custPhone, etaText, ownerName, ownerPhone, ownerEmail, eventLink, smsMessage);

    // Update spreadsheet status
    writeSmsStatusByEventId_(eventId, smsSuccess);
    setRepliesOwnerByEventId_(eventId, `${ownerName} (${ownerPhone})`);

    console.log('✅ ETA process completed successfully');
    return createJsonResponse_({ 
      ok: true, 
      eta: etaText, 
      smsOk: smsSuccess 
    });

  } catch (error) {
    console.error('❌ doPost error:', error);
    return createJsonResponse_({ 
      ok: false, 
      error: `Server error: ${error.message}` 
    });
  }
}

// New function for google.script.run approach
function processEtaSubmission(submissionData) {
  try {
    console.log('📨 processEtaSubmission called with:', submissionData);
    
    // Extract and validate form data
    const eventId = (submissionData.eventId || '').trim();
    const addr = (submissionData.addr || '').trim();
    const custPhone = normalizePhone_(submissionData.cust || '');
    const ownerName = (submissionData.ownerName || '').trim();
    const ownerPhone = normalizePhone_(submissionData.ownerPhone || '');
    const ownerEmail = (submissionData.ownerEmail || '').trim();
    const eventLink = (submissionData.eventLink || '').trim();
    const originLat = Number(submissionData.originLat || '');
    const originLng = Number(submissionData.originLng || '');

    console.log('📋 Processed submission data:', {
      eventId, addr, custPhone, ownerName, ownerPhone, ownerEmail, eventLink
    });

    // Validation
    const errors = [];
    if (!eventId) errors.push('Event ID');
    if (!addr) errors.push('Address');
    if (!custPhone) errors.push('Customer phone');
    if (!ownerName) errors.push('Your name');
    if (!ownerPhone) errors.push('Your phone');
    
    if (errors.length > 0) {
      const errorMsg = `Missing required fields: ${errors.join(', ')}`;
      console.log('❌ Validation failed:', errorMsg);
      return { ok: false, error: errorMsg };
    }

    // Check for recent duplicate sends
    const lastSentIso = getLastSentIsoByEventId_(eventId);
    if (lastSentIso && wasSentRecentlyIso_(lastSentIso, DUP_WINDOW_MIN)) {
      const errorMsg = `ETA already sent within ${DUP_WINDOW_MIN} minutes. Please wait before sending again.`;
      console.log('⏰ Duplicate send blocked:', errorMsg);
      return { ok: false, error: errorMsg };
    }

    // Compute ETA using Maps if origin provided; otherwise fallback to fixed padding
    let etaMinutes = ETA_PADDING_MIN;
    let etaBreakdown = null;
    try {
      if (!isNaN(originLat) && !isNaN(originLng) && addr) {
        const origin = `${originLat},${originLng}`;
        const directions = Maps.newDirectionFinder()
          .setOrigin(origin)
          .setDestination(addr)
          .setMode(Maps.DirectionFinder.Mode.DRIVING)
          .getDirections();
        const route = directions?.routes?.[0];
        const leg = route?.legs?.[0];
        if (leg?.duration?.value) {
          const driveMin = Math.ceil((Number(leg.duration.value) || 0) / 60);
          etaMinutes = driveMin + ETA_PADDING_MIN; // add 10-min padding
          etaBreakdown = { driveMinutes: driveMin, paddingMinutes: ETA_PADDING_MIN };
        }
      }
    } catch (e) {
      console.warn('ETA maps computation failed, falling back:', e);
    }
    const etaText = `${etaMinutes} min`;
    console.log('⏱ ETA calculated:', etaText, etaBreakdown ? etaBreakdown : '(fixed)');

    // Send SMS to customer
    const smsMessage = buildProfessionalEtaMessage_({
      etaText,
      address: addr,
      ownerName,
      includeSafety: true,
      breakdown: etaBreakdown
    });
    console.log('📱 Sending SMS to customer:', custPhone);
    
    let smsSuccess = false;
    if (eventId === 'test') {
      console.log('🧪 Test mode detected in processEtaSubmission - skipping Twilio send');
      smsSuccess = true;
    } else {
      smsSuccess = sendTwilioSms_(custPhone, smsMessage);
    }
    console.log('📱 SMS result:', smsSuccess ? 'Success' : 'Failed');

    // Update reply routing for customer responses
    upsertRouting_(custPhone, { ownerName, ownerPhone, ownerEmail, eventId, eventLink });

    // Update calendar event with installer info
    updateCalendarWithOwner_(eventId, ownerName, ownerPhone);

    // Send email notification
    sendEmailNotification_(custPhone, etaText, ownerName, ownerPhone, ownerEmail, eventLink, smsMessage);

    // Update spreadsheet status
    writeSmsStatusByEventId_(eventId, smsSuccess);
    setRepliesOwnerByEventId_(eventId, `${ownerName} (${ownerPhone})`);

    console.log('✅ ETA process completed successfully');
    return { 
      ok: true, 
      eta: etaText, 
      smsOk: smsSuccess 
    };

  } catch (error) {
    console.error('❌ processEtaSubmission error:', error);
    return { 
      ok: false, 
      error: `Server error: ${error.message}` 
    };
  }
}

/**** ===================== TWILIO HELPERS ===================== ****/
function sendTwilioSms_(toE164, message) {
  try {
    const SID  = getSecret_('TWILIO_ACCOUNT_SID');
    const TOK  = getSecret_('TWILIO_AUTH_TOKEN');
    const FROM = getSecret_('TWILIO_FROM', '');
    const MSID = 'MG33edb59af90fe9adaacb23fa4283293a'; // Your messaging service SID

    // Check if required credentials are present
    if (!SID || !TOK) {
      console.error('Twilio credentials missing. SID:', !!SID, 'TOK:', !!TOK);
      throw new Error('Twilio credentials not configured in Script Properties');
    }

    if (!MSID && !FROM) {
      console.error('No Twilio FROM number or Messaging Service SID configured');
      throw new Error('Either TWILIO_FROM or TWILIO_MESSAGING_SERVICE_SID must be configured');
    }

    const url = `https://api.twilio.com/2010-04-01/Accounts/${encodeURIComponent(SID)}/Messages.json`;
    const payload = { To: toE164, Body: message };
    if (MSID) payload.MessagingServiceSid = MSID; else payload.From = FROM;

    console.log('Sending SMS to:', toE164, 'Payload:', payload);

    const resp = UrlFetchApp.fetch(url, {
      method: 'post',
      payload,
      muteHttpExceptions: true,
      headers: { 'Authorization': 'Basic ' + Utilities.base64Encode(`${SID}:${TOK}`) }
    });
    
    const code = resp.getResponseCode();
    const responseText = resp.getContentText();
    
    console.log('Twilio response code:', code, 'Response:', responseText);
    
    if (code >= 200 && code < 300) {
      return true;
    } else {
      console.error('Twilio API error:', code, responseText);
      throw new Error(`Twilio API error: ${code} - ${responseText}`);
    }
  } catch (error) {
    console.error('SMS sending failed:', error);
    throw error;
  }
}

// *** ENHANCED SMS FORWARDING WITH FALLBACK PHONE ***
function handleTwilioInbound_(p) {
  console.log('📞 handleTwilioInbound started with params:', p);
  
  const from = normalizePhone_(p.From || '');
  const to   = normalizePhone_(p.To   || '');
  const body = (p.Body || '').trim();

  console.log('📞 Normalized data:', { from, to, body });

  try {
    // Get script properties for fallback
    const FALLBACK_OWNER_PHONE = getSecret_('FALLBACK_OWNER_PHONE', '');
    const OWNER_EMAIL = getSecret_('OWNER_EMAIL', 'almagranite59@gmail.com');
    
    console.log('📋 Script properties:', { 
      hasFallbackPhone: !!FALLBACK_OWNER_PHONE,
      fallbackPhone: FALLBACK_OWNER_PHONE,
      hasOwnerEmail: !!OWNER_EMAIL 
    });

    // Find routing for this customer
    const route = findRoutingByCustomer_(from);
    console.log('🔍 Route lookup result:', route);

    // Get customer name from main spreadsheet if not in routing
    let customerName = 'Unknown Customer';
    if (route && route.eventId) {
      const rowData = getRowDataByEventId_(route.eventId);
      if (rowData && rowData.customerName) {
        customerName = rowData.customerName;
      }
    }

    const smsForwarded = [];

    // Forward to installer if route found
    if (route && route.ownerPhone) {
      try {
        const installerMsg = `🔔 Customer Reply from ${customerName} (${from}):\n"${body}"\n\nReply to this message to respond to the customer.`;
        sendTwilioSms_(route.ownerPhone, installerMsg);
        smsForwarded.push(route.ownerPhone);
        console.log('✅ SMS forwarded to installer:', route.ownerPhone);
      } catch (error) {
        console.error('❌ Failed to forward to installer:', error);
      }
    }

    // *** ALWAYS FORWARD TO FALLBACK OWNER FOR OVERSIGHT ***
    if (FALLBACK_OWNER_PHONE && !smsForwarded.includes(FALLBACK_OWNER_PHONE)) {
      try {
        const fallbackMsg = `🔔 Customer Reply from ${customerName} (${from}):\n"${body}"\n\n${route ? `Assigned to: ${route.ownerName} (${route.ownerPhone})` : 'No installer assigned'}`;
        sendTwilioSms_(FALLBACK_OWNER_PHONE, fallbackMsg);
        smsForwarded.push(FALLBACK_OWNER_PHONE);
        console.log('✅ SMS forwarded to fallback owner:', FALLBACK_OWNER_PHONE);
      } catch (error) {
        console.error('❌ Failed to forward to fallback owner:', error);
      }
    }

    // Email notification
    try {
      const subject = `Customer ${customerName} replied (${from})`;
      const html = `
        <p><b>From:</b> ${customerName} (${from})</p>
        <p><b>To (Twilio):</b> ${to}</p>
        ${route?.eventLink ? `<p><b>Event:</b> <a href="${route.eventLink}">open</a></p>` : ''}
        ${route ? `<p><b>Replies owner:</b> ${route.ownerName} (${route.ownerPhone}) ${route.ownerEmail ? '&lt;'+route.ownerEmail+'&gt;' : ''}</p>` : ''}
        <hr><pre>${body}</pre>`;
      GmailApp.sendEmail(OWNER_EMAIL, subject, body, { htmlBody: html, cc: route?.ownerEmail || undefined });
      console.log('✅ Email notification sent to:', OWNER_EMAIL);
    } catch (emailError) {
      console.error('❌ Failed to send email notification:', emailError);
    }

    console.log('✅ SMS processing completed. Forwarded to:', smsForwarded);

  } catch (error) {
    console.error('❌ handleTwilioInbound ERROR:', error);
  }

  return ContentService.createTextOutput('OK').setMimeType(ContentService.MimeType.TEXT);
}

// Handle Twilio delivery status callbacks from the Messaging Service
function handleTwilioStatusCallback_(p) {
  try {
    const status = (p.MessageStatus || p.SmsStatus || '').toLowerCase();
    const messageSid = p.MessageSid || '';
    const toCustomer = normalizePhone_(p.To || ''); // recipient (customer)
    const fromTwilio = normalizePhone_(p.From || '');
    const errorCode = p.ErrorCode || '';
    const errorMessage = p.ErrorMessage || '';

    console.log('📊 Twilio Status Callback:', { status, messageSid, toCustomer, fromTwilio, errorCode, errorMessage });

    // Try to map the status back to the most recent event via routing sheet
    let routed = null;
    if (toCustomer) {
      routed = findRoutingByCustomer_(toCustomer);
    }

    if (routed?.eventId) {
      const delivered = status === 'delivered' || status === 'sent';
      writeSmsStatusByEventId_(routed.eventId, delivered);
    }

    // Notify owner on hard failures
    if (status === 'failed' || status === 'undelivered') {
      try {
        const OWNER_EMAIL = getSecret_('OWNER_EMAIL', 'almagranite59@gmail.com');
        const subject = `❗SMS ${status.toUpperCase()} to ${toCustomer}`;
        const body = `MessageSid: ${messageSid}\nStatus: ${status}\nTo: ${toCustomer}\nFrom(Twilio): ${fromTwilio}\nErrorCode: ${errorCode}\nErrorMessage: ${errorMessage}`;
        GmailApp.sendEmail(OWNER_EMAIL, subject, body);
      } catch (_) {}
    }

    return ContentService.createTextOutput('OK').setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    console.error('❌ Status callback handler error:', err);
    return ContentService.createTextOutput('ERR').setMimeType(ContentService.MimeType.TEXT);
  }
}

/**** ===================== REPLY ROUTING SHEET ===================== ****/
const ROUTING_SHEET = 'Reply Routing'; // CustomerPhone | OwnerName | OwnerPhone | OwnerEmail | EventId | EventLink | LastClick

function getRoutingSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(ROUTING_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ROUTING_SHEET);
    sh.getRange(1,1,1,7).setValues([['CustomerPhone','OwnerName','OwnerPhone','OwnerEmail','EventId','EventLink','LastClick']]);
  }
  return sh;
}
function upsertRouting_(customerPhone, { ownerName, ownerPhone, ownerEmail, eventId, eventLink }) {
  const sh = getRoutingSheet_();
  const data = sh.getDataRange().getValues();
  const now = new Date();
  for (let i=1;i<data.length;i++){
    if (normalizePhone_(data[i][0]) === customerPhone) {
      sh.getRange(i+1,2,1,6).setValues([[ownerName, ownerPhone, ownerEmail, eventId, eventLink, now]]);
      return;
    }
  }
  sh.appendRow([customerPhone, ownerName, ownerPhone, ownerEmail, eventId, eventLink, now]);
}
function findRoutingByCustomer_(customerPhone) {
  const sh = getRoutingSheet_();
  const data = sh.getDataRange().getValues();
  for (let i=data.length-1;i>=1;i--){
    if (normalizePhone_(data[i][0]) === customerPhone) {
      return {
        ownerName: data[i][1],
        ownerPhone: normalizePhone_(data[i][2]),
        ownerEmail: data[i][3],
        eventId: data[i][4],
        eventLink: data[i][5]
      };
    }
  }
  return null;
}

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

function writeBack_({ sheet, row, headers, result }) {
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.eventId),   result.eventId);
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.eventLink), result.eventLink);
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.folderLink),result.folderLink);
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.onTheWay),  result.onTheWayLink || '');
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.status),    result.status);
  safeWriteCell_(sheet, row, findHeader_(headers, HEADER_PATTERNS.error),     '');
}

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

/**** ===================== GENERAL HELPERS ===================== ****/
function getRowDataByEventId_(eventId) {
  console.log('Looking up row data for eventId:', eventId);
  
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getActiveSheet();
  const headers = getHeaders_(sh);
  const idCol = findHeader_(headers, HEADER_PATTERNS.eventId);
  
  console.log('Headers found:', headers);
  console.log('Event ID column index:', idCol);
  
  if (idCol < 0) {
    console.error('Event ID column not found in headers');
    return null;
  }
  
  const lastRow = sh.getLastRow();
  console.log('Searching rows 2 to', lastRow);
  
  for (let r = 2; r <= lastRow; r++) {
    const cellEventId = String(sh.getRange(r, idCol + 1).getValue());
    if (cellEventId === eventId) {
      console.log('Found matching row:', r);
      
      const rowValues = sh.getRange(r, 1, 1, headers.length).getValues()[0];
      console.log('Raw row values:', rowValues);
      
      const data = extractRowData_({ headers, rowValues });
      console.log('Extracted data:', data);
      
      const phoneCol = findHeader_(headers, HEADER_PATTERNS.phone);
      const rawPhone = phoneCol >= 0 ? rowValues[phoneCol] : '';
      const normalizedPhone = normalizePhone_(data.phone);
      
      console.log('Phone lookup - Column:', phoneCol, 'Raw phone:', rawPhone, 'Normalized:', normalizedPhone);
      
      const result = {
        address: data.address,
        phone: normalizedPhone,
        customerName: data.name, // Include customer name
        eventLink: sh.getRange(r, findHeader_(headers, HEADER_PATTERNS.eventLink) + 1).getValue()
      };
      
      console.log('Returning row data:', result);
      return result;
    }
  }
  
  console.log('No matching row found for eventId:', eventId);
  return null;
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

function getFolderByIdOrUrl_(idOrUrl) {
  let id = idOrUrl;
  const m = String(idOrUrl).match(/[-\w]{25,}/);
  if (m) id = m[0];
  return DriveApp.getFolderById(id);
}

function normalizeAttachmentUrls_(cell) {
  const s = String(cell || '');
  if (!s) return [];
  return s.split(/[\s,;\n]+/).map(u => u.trim()).filter(Boolean);
}

function copyAttachmentsIntoFolder_(urls, folder, baseName) {
  let count = 0;
  const names = [];
  urls.forEach((u, i) => {
    try {
      const idMatch = u.match(/[-\w]{25,}/);
      if (!idMatch) return;
      const file = DriveApp.getFileById(idMatch[0]);
      const copy = file.makeCopy(`${baseName} - ${file.getName()}`, folder);
      names.push(copy.getName());
      count++;
    } catch (_) {}
  });
  return { count, names };
}

function computeNearestMeasurements_(address, startDate, daysForward, takeN, excludeCustomerName = null) {
  try {
    console.log(`🔍 computeNearestMeasurements_ called with:`, { address, startDate: startDate.toDateString(), daysForward, takeN, excludeCustomerName });
    const cal = CalendarApp.getCalendarById(CALENDAR_ID);
    if (!cal) {
      console.error(`❌ Calendar not found with ID: ${CALENDAR_ID}`);
      return [];
    }
    console.log(`✅ Calendar found: ${cal.getName()}`);
    const end = new Date(startDate.getTime() + (daysForward * 24 * 3600 * 1000));
    const events = cal.getEvents(startDate, end);
    
    console.log(`🔍 Looking for events from ${startDate.toDateString()} to ${end.toDateString()}, found ${events.length} events`);
    
    // Filter out the current event if customer name is provided
    let filteredEvents = events;
    if (excludeCustomerName) {
      filteredEvents = events.filter(ev => {
        const title = ev.getTitle();
        const customerName = title.split('—')[0].trim();
        return customerName !== excludeCustomerName;
      });
      console.log(`🔍 After filtering out current customer "${excludeCustomerName}": ${filteredEvents.length} events remaining`);
    }
    
    // Calculate distance and driving time for each event
    const eventsWithDistance = filteredEvents.map(ev => {
      const eventLocation = ev.getLocation();
      
      let distance = null;
      let duration = null;
      let distanceValue = null; // Add numeric distance for sorting
      
      // Only calculate distance/duration if we have both origin and destination
      console.log(`📍 Event location: "${eventLocation}", Origin address: "${address}"`);
      if (eventLocation && address) {
        try {
          // Get driving directions from current address to event location
          const directions = Maps.newDirectionFinder()
            .setOrigin(address)
            .setDestination(eventLocation)
            .setMode(Maps.DirectionFinder.Mode.DRIVING)
            .getDirections();
            
          if (directions.routes && directions.routes.length > 0) {
            const route = directions.routes[0];
            if (route.legs && route.legs.length > 0) {
              const leg = route.legs[0];
              distance = leg.distance.text; // e.g., "5.2 mi"
              duration = leg.duration.text; // e.g., "12 mins"
              distanceValue = leg.distance.value; // Numeric distance in meters
            }
          }
        } catch (e) {
          // If Maps API fails, show without distance/duration
          distance = "-- mi";
          duration = "-- mins";
          distanceValue = Infinity;
        }
      } else {
        // No location or no origin address - show placeholder
        distance = "-- mi";
        duration = "-- mins";
        distanceValue = Infinity;
      }
      
      return {
        event: ev,
        distance: distance,
        duration: duration,
        distanceValue: distanceValue, // Add numeric distance for sorting
        location: eventLocation || 'No location specified'
      };
    }); // Don't filter out null entries anymore - we want all events
    
    console.log(`📊 Events with distance calculated: ${eventsWithDistance.length}`);
    
    // Filter out events outside Ohio/Kentucky (roughly 500 miles = 804,672 meters)
    const localEvents = eventsWithDistance.filter(item => {
      if (item.distanceValue === Infinity || item.distanceValue > 804672) {
        console.log(`🌍 Filtering out distant event: ${item.event.getTitle()} (${item.distance})`);
        return false;
      }
      return true;
    });
    
    console.log(`📍 Local events (within ~500 miles): ${localEvents.length}`);
    
    // Sort by closest distance (numeric value) and take the top N
    const sortedEvents = localEvents.sort((a, b) => {
      // Sort by actual numeric distance
      if (a.distanceValue !== Infinity && b.distanceValue !== Infinity) {
        return a.distanceValue - b.distanceValue;
      }
      // If one has valid distance and other doesn't, prioritize the one with distance
      if (a.distanceValue !== Infinity && b.distanceValue === Infinity) return -1;
      if (a.distanceValue === Infinity && b.distanceValue !== Infinity) return 1;
      // If neither has valid distance, sort by date
      return a.event.getStartTime() - b.event.getStartTime();
    });
    
    const topEvents = sortedEvents.slice(0, takeN);
    console.log(`🎯 Top ${takeN} events selected:`, topEvents.map(e => `${e.event.getTitle()} (${e.distance})`));
    
    const result = topEvents.map(item => {
      try {
        // Handle all-day events vs time-specific events
        let when;
        try {
          if (item.event.isAllDayEvent()) {
            when = Utilities.formatDate(item.event.getStartTime(), TZ, 'EEE M/d');
            when += ' (All Day)';
          } else {
            when = Utilities.formatDate(item.event.getStartTime(), TZ, 'EEE M/d h:mma');
          }
        } catch (dateError) {
          console.warn('Date formatting error for event:', item.event.getTitle(), dateError);
          when = 'Date Error';
        }
        
        // Extract customer name from title (everything before first "—")
        const fullTitle = item.event.getTitle();
        const customerName = fullTitle.split('—')[0].trim();
        
        // Create a much more readable format with proper spacing
        return [
          `📅 ${when}`,
          `👤 ${customerName}`,
          `📍 ${item.location}`,
          `🚗 ${item.distance} • ${item.duration}`,
          '' // Empty line for spacing between items
        ].join('\n');
      } catch (itemError) {
        console.error('Error processing event item:', item.event.getTitle(), itemError);
        return `📅 Error processing event\n👤 ${item.event.getTitle()}\n📍 Error occurred\n🚗 -- mi • -- mins\n`;
      }
    });
    
    console.log(`✅ Final nearby measurements result:`, result);
    return result;
  } catch (e) { 
    console.error('Error in computeNearestMeasurements_:', e);
    return []; 
  }
}

function makeEventUrl_(calendarId, eventId) {
  // Google Calendar event link uses eid = base64_websafe(eventId + " " + calendarId)
  const eid = Utilities.base64EncodeWebSafe(`${eventId} ${calendarId}`);
  return `https://calendar.google.com/calendar/event?eid=${eid}`;
}

function shortenUrl_(url) { return url; } // no shortener configured; return as-is
function makeCalendarSafeLink_(url) { return url; }

function stripOldOtwBlocks_(desc, visStart, visEnd, invStart, invEnd) {
  const re = new RegExp(`${invStart}[\\s\\S]*?${invEnd}`, 'g');
  desc = desc.replace(re, '');
  const re2 = new RegExp(`${visStart}[\\s\\S]*?${visEnd}`, 'g');
  desc = desc.replace(re2, '');
  return desc;
}

function getLastSentIsoByEventId_(eventId) {
  const sh = SpreadsheetApp.getActiveSheet();
  const headers = getHeaders_(sh);
  const idCol = findHeader_(headers, HEADER_PATTERNS.eventId);
  const isoCol = findHeader_(headers, HEADER_PATTERNS.lastSentIso);
  if (idCol < 0 || isoCol < 0) return '';
  const values = sh.getRange(2,1,sh.getLastRow()-1,Math.max(idCol,isoCol)+1).getValues();
  for (let i=0;i<values.length;i++){
    if (String(values[i][idCol]) === eventId) return String(values[i][isoCol] || '');
  }
  return '';
}
function writeSmsStatusByEventId_(eventId, ok) {
  const sh = SpreadsheetApp.getActiveSheet();
  const headers = getHeaders_(sh);
  const idCol = findHeader_(headers, HEADER_PATTERNS.eventId);
  const statusCol = findHeader_(headers, HEADER_PATTERNS.sentStatus);
  const isoCol = findHeader_(headers, HEADER_PATTERNS.lastSentIso);
  if (idCol < 0) return;
  const lastRow = sh.getLastRow();
  for (let r=2;r<=lastRow;r++){
    if (String(sh.getRange(r, idCol+1).getValue()) === eventId) {
      if (statusCol >= 0) sh.getRange(r, statusCol+1).setValue(ok ? '✅ Sent' : '❌ Failed');
      if (isoCol >= 0) sh.getRange(r, isoCol+1).setValue(new Date().toISOString());
      return;
    }
  }
}
function setRepliesOwnerByEventId_(eventId, text) {
  const sh = SpreadsheetApp.getActiveSheet();
  const headers = getHeaders_(sh);
  const idCol = findHeader_(headers, HEADER_PATTERNS.eventId);
  const col = findHeader_(headers, HEADER_PATTERNS.repliesOwner);
  if (idCol < 0 || col < 0) return;
  const lastRow = sh.getLastRow();
  for (let r=2;r<=lastRow;r++){
    if (String(sh.getRange(r, idCol+1).getValue()) === eventId) {
      sh.getRange(r, col+1).setValue(text);
      return;
    }
  }
}
function wasSentRecentlyIso_(iso, windowMin) {
  try {
    const t = new Date(iso).getTime();
    return (Date.now() - t) < windowMin*60*1000;
  } catch(_) { return false; }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Helper function for creating JSON responses (cleaner version)
function createJsonResponse_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// Update calendar event with owner information
function updateCalendarWithOwner_(eventId, ownerName, ownerPhone) {
  try {
    console.log('📅 Updating calendar event with owner info');
    const cal = CalendarApp.getCalendarById(CALENDAR_ID);
    const event = cal.getEventById(eventId);
    
    if (!event) {
      console.log('⚠ Calendar event not found for ID:', eventId);
      return;
    }

    let description = event.getDescription() || '';
    
    // Remove any existing owner lines
    description = description.replace(/Replies owner.*?\n/g, '');
    
    // Add new owner line at the end
    const ownerLine = `\nReplies owner / Propietario de respuestas: ${ownerName} (${ownerPhone})`;
    description += ownerLine;
    
    event.setDescription(description);
    console.log('✅ Calendar event updated with owner info');
    
  } catch (error) {
    console.error('❌ Error updating calendar:', error);
  }
}

// Send email notification
function sendEmailNotification_(custPhone, etaText, ownerName, ownerPhone, ownerEmail, eventLink, smsMessage) {
  try {
    console.log('📧 Sending email notification');
    const OWNER_EMAIL = getSecret_('OWNER_EMAIL', 'almagranite59@gmail.com');
    
    const subject = `🚗 ETA Sent to ${custPhone} | ${etaText}`;
    const htmlBody = `
      <div style="font-family: Arial, sans-serif; max-width: 600px;">
        <h3>🚗 ETA Message Sent</h3>
        <p><strong>Customer:</strong> ${custPhone}</p>
        <p><strong>ETA:</strong> ${etaText}</p>
        <p><strong>Installer / Measuring Technician:</strong> ${ownerName} (${ownerPhone})</p>
        ${ownerEmail ? `<p><strong>Installer Email:</strong> ${ownerEmail}</p>` : ''}
        ${eventLink ? `<p><strong>Calendar Event:</strong> <a href="${eventLink}">View Event</a></p>` : ''}
        <hr>
        <h4>Message Sent:</h4>
        <div style="background: #f5f5f5; padding: 10px; border-radius: 5px;">
          ${smsMessage}
        </div>
      </div>
    `;
    
    const emailOptions = {
      htmlBody: htmlBody
    };
    
    // Add CC if installer email provided
    if (ownerEmail) {
      emailOptions.cc = ownerEmail;
    }
    
    GmailApp.sendEmail(OWNER_EMAIL, subject, smsMessage, emailOptions);
    console.log('✅ Email notification sent');
    
  } catch (error) {
    console.error('❌ Error sending email:', error);
  }
}

// Build the approved SMS message with spacing and dual sections
function buildProfessionalEtaMessage_({ etaText, ownerName }) {
  const brand = 'Alma Granite Team';
  const truck = '🚚';
  const hammer = '🔨';
  const who = ownerName ? ` – ${ownerName} (Installer / Measuring Technician)` : '';

  const lines = [
    `${brand} ${truck}${hammer}${who}`,
    `On the way — ETA ~${etaText}.`,
    '',
    '📏 Measurement (if scheduled):',
    'Please clear everything off the counters and have all cutouts ready (sink, cooktop, etc.).',
    '',
    '🛠️ Installation (if scheduled):',
    'Please secure pets and keep a clear path to the counters.',
    '',
    'Reply if you need anything.'
  ];

  const msg = lines.join('\n');
  return msg.length > 480 ? msg.slice(0, 477) + '…' : msg;
}

function normalizePhone_(raw) {
  if (!raw) return '';
  
  // Convert to string and remove all non-digits
  let digits = String(raw).replace(/\D+/g, '');
  
  console.log('Phone normalization input:', raw, 'Digits extracted:', digits);
  
  // Handle different cases
  if (digits.length === 11 && digits.startsWith('1')) {
    // 11 digits starting with 1: 15551234567 -> +15551234567
    return '+' + digits;
  } else if (digits.length === 10) {
    // 10 digits: 5551234567 -> +15551234567
    return '+1' + digits;
  } else if (digits.length === 11 && !digits.startsWith('1')) {
    // 11 digits not starting with 1, assume country code + 10 digit number
    return '+' + digits;
  } else if (digits.length > 11) {
    // More than 11 digits, take the last 10 and add +1
    const last10 = digits.slice(-10);
    return '+1' + last10;
  } else if (digits.length >= 7) {
    // 7-9 digits, pad with +1 and assume it's a US number
    return '+1' + digits;
  } else {
    // Too few digits, return empty
    console.warn('Phone number too short:', raw, 'digits:', digits);
    return '';
  }
}

function getShortStreet_(full) {
  const s = String(full || '');
  if (!s) return '';
  const first = s.split(',')[0].trim();
  // Enforce "number + street name"
  const m = first.match(/^\s*(\d+\s+.*)$/);
  return m ? m[1].trim() : first;
}

function getSecret_(key, fallback = '') {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  return (v == null || v === '') ? fallback : v;
}

/**** ===================== ADDRESS NORMALIZATION (Geocoding API) ===================== ****/
function normalizeAddress_(raw) {
  const addr = String(raw || '').trim();
  if (!addr) return { ok:false, formatted:addr, shortStreet:addr };

  const key = getSecret_('MAPS_API_KEY', null);
  if (!key) throw new Error('Missing MAPS_API_KEY in Script properties.');

  const url = 'https://maps.googleapis.com/maps/api/geocode/json'
    + '?address=' + encodeURIComponent(addr)
    + '&components=country:US'
    + '&key=' + encodeURIComponent(key);

  const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const data = JSON.parse(resp.getContentText() || '{}');

  if (data.status !== 'OK' || !data.results || !data.results.length) {
    return { ok:false, formatted:addr, shortStreet:getShortStreet_(addr) };
  }

  const r = data.results[0];
  const comps = {};
  (r.address_components || []).forEach(c => (c.types || []).forEach(t => comps[t] = c.long_name));
  const shortStreet = [comps.street_number, comps.route].filter(Boolean).join(' ');

  return { ok:true, formatted: r.formatted_address || addr, shortStreet: shortStreet || getShortStreet_(addr) };
}

/**** ===================== DIAGNOSTICS ===================== ****/
function runDiagnostics_() {
  const props = PropertiesService.getScriptProperties();
  const hasKey = !!props.getProperty('MAPS_API_KEY');
  SpreadsheetApp.getActive().toast(`Diagnostics: MAPS_API_KEY ${hasKey ? '✅ set' : '❌ missing'}`);
}

function testTwilioSms_() {
  try {
    // Get your personal phone number to test SMS
    const ui = SpreadsheetApp.getUi();
    const response = ui.prompt('Test SMS', 'Enter YOUR phone number (any format - 10 digits, with/without dashes, etc.):', ui.ButtonSet.OK_CANCEL);
    
    if (response.getSelectedButton() !== ui.Button.OK) {
      return false;
    }
    
    const rawPhone = response.getResponseText().trim();
    if (!rawPhone) {
      ui.alert('Please enter a phone number');
      return false;
    }
    
    // Use our flexible phone normalization
    const normalizedPhone = normalizePhone_(rawPhone);
    if (!normalizedPhone) {
      ui.alert(`Could not normalize phone number: ${rawPhone}\nPlease enter at least 10 digits.`);
      return false;
    }
    
    const testMessage = 'Test SMS from Almagranite Scheduling System - Twilio is working! 🎉';
    
    console.log('Starting Twilio SMS test');
    console.log('Raw input:', rawPhone);
    console.log('Normalized to:', normalizedPhone);
    
    const result = sendTwilioSms_(normalizedPhone, testMessage);
    
    if (result) {
      console.log('✅ SMS test successful!');
      SpreadsheetApp.getActive().toast(`✅ SMS sent successfully!\nFrom: ${rawPhone}\nTo: ${normalizedPhone}\nCheck your phone.`);
    } else {
      console.log('❌ SMS test failed');
      SpreadsheetApp.getActive().toast('❌ SMS test failed. Check execution logs.');
    }
    
    return result;
  } catch (error) {
    console.error('SMS test error:', error);
    SpreadsheetApp.getActive().toast(`❌ SMS test error: ${error.message}`);
    return false;
  }
}

function testPhoneNormalization_() {
  const testCases = [
    '5135920013',      // 10 digits
    '513-592-0013',    // with dashes
    '(513) 592-0013',  // with parentheses and spaces
    '+15135920013',    // already formatted
    '15135920013',     // 11 digits with 1
    '513.592.0013',    // with dots
    '513 592 0013',    // with spaces
    '5132936576',      // another 10 digit number
  ];
  
  console.log('Testing phone normalization:');
  const results = [];
  
  testCases.forEach(testCase => {
    const normalized = normalizePhone_(testCase);
    results.push(`${testCase} → ${normalized}`);
    console.log(`${testCase} → ${normalized}`);
  });
  
  const message = 'Phone normalization test results:\n' + results.join('\n');
  SpreadsheetApp.getActive().toast(message);
  
  return results;
}

function debugRowDataLookup_() {
  try {
    // Get current selected row
    const sheet = SpreadsheetApp.getActiveSheet();
    const row = sheet.getActiveCell().getRow();
    
    if (row === 1) {
      SpreadsheetApp.getActive().toast('❌ Please select a data row (not header)');
      return;
    }
    
    const headers = getHeaders_(sheet);
    const eventIdCol = findHeader_(headers, HEADER_PATTERNS.eventId);
    
    if (eventIdCol < 0) {
      SpreadsheetApp.getActive().toast('❌ Event ID column not found');
      return;
    }
    
    const eventId = String(sheet.getRange(row, eventIdCol + 1).getValue()).trim();
    
    if (!eventId) {
      SpreadsheetApp.getActive().toast('❌ No Event ID in selected row');
      return;
    }
    
    console.log('=== DEBUGGING ROW DATA LOOKUP ===');
    console.log('Selected row:', row);
    console.log('Event ID from selected row:', eventId);
    
    // Test the lookup function
    const rowData = getRowDataByEventId_(eventId);
    
    if (rowData) {
      const message = `✅ Row data found!\nAddress: ${rowData.address}\nPhone: ${rowData.phone}\nEvent Link: ${rowData.eventLink ? 'Yes' : 'No'}`;
      SpreadsheetApp.getActive().toast(message);
      console.log('Row data lookup successful:', rowData);
    } else {
      SpreadsheetApp.getActive().toast('❌ Row data not found for this Event ID');
      console.log('Row data lookup failed for eventId:', eventId);
    }
    
  } catch (error) {
    console.error('Debug lookup error:', error);
    SpreadsheetApp.getActive().toast(`❌ Error: ${error.message}`);
  }
}

function testCustomerPhoneLookup_() {
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    const row = sheet.getActiveCell().getRow();
    
    if (row === 1) {
      SpreadsheetApp.getActive().toast('❌ Please select a data row (not header)');
      return;
    }
    
    console.log('=== TESTING CUSTOMER PHONE LOOKUP PROCESS ===');
    
    const headers = getHeaders_(sheet);
    const eventIdCol = findHeader_(headers, HEADER_PATTERNS.eventId);
    const phoneCol = findHeader_(headers, HEADER_PATTERNS.phone);
    
    console.log('Available headers:', headers);
    console.log('Event ID column index:', eventIdCol);
    console.log('Phone column index:', phoneCol);
    
    if (eventIdCol < 0) {
      SpreadsheetApp.getActive().toast('❌ Event ID column not found');
      return;
    }
    
    const eventId = String(sheet.getRange(row, eventIdCol + 1).getValue()).trim();
    console.log('Event ID from selected row:', eventId);
    
    if (!eventId) {
      SpreadsheetApp.getActive().toast('❌ No Event ID in selected row');
      return;
    }
    
    // Test 1: Direct phone lookup from current row
    let rawPhoneFromRow = '';
    if (phoneCol >= 0) {
      rawPhoneFromRow = String(sheet.getRange(row, phoneCol + 1).getValue()).trim();
      console.log('Raw phone from current row:', rawPhoneFromRow);
      const normalizedDirect = normalizePhone_(rawPhoneFromRow);
      console.log('Normalized direct phone:', normalizedDirect);
    } else {
      console.log('❌ Phone column not found in headers');
    }
    
    // Test 2: Lookup via getRowDataByEventId (what the ETA form uses)
    console.log('\n=== Testing getRowDataByEventId lookup ===');
    const rowData = getRowDataByEventId_(eventId);
    
    if (rowData) {
      console.log('Row data lookup result:', rowData);
      console.log('Customer phone via lookup:', rowData.phone);
    } else {
      console.log('❌ getRowDataByEventId returned null');
    }
    
    // Test 3: Simulate ETA form doGet lookup (simplified URL approach)
    console.log('\n=== Testing doGet parameter simulation ===');
    const mockParams = { eid: eventId };
    
    if (mockParams.eid) {
      const lookupData = getRowDataByEventId_(mockParams.eid);
      if (lookupData) {
        console.log('ETA form would get customer phone:', lookupData.phone);
        console.log('ETA form would get address:', lookupData.address);
      } else {
        console.log('❌ ETA form lookup would fail');
      }
    }
    
    // Test 4: Simulate full ETA doPost process
    console.log('\n=== Testing doPost parameter processing ===');
    const mockDoPostParams = {
      eventId: eventId,
      addr: rowData?.address || 'test address',
      cust: rowData?.phone || rawPhoneFromRow,
      ownerName: 'Test Owner',
      ownerPhone: '5132936576',
      ownerEmail: 'test@example.com'
    };
    
    console.log('Mock doPost parameters:', mockDoPostParams);
    
    const custPhoneNormalized = normalizePhone_(mockDoPostParams.cust || '');
    const ownerPhoneNormalized = normalizePhone_(mockDoPostParams.ownerPhone || '');
    
    console.log('Customer phone normalized for SMS:', custPhoneNormalized);
    console.log('Owner phone normalized:', ownerPhoneNormalized);
    
    // Summary
    const summary = [
      'CUSTOMER PHONE LOOKUP TEST RESULTS:',
      '',
      `1. Raw phone from row ${row}: "${rawPhoneFromRow}"`,
      `2. Direct normalization: "${normalizePhone_(rawPhoneFromRow)}"`,
      `3. Via getRowDataByEventId: "${rowData?.phone || 'NOT FOUND'}"`,
      `4. Final normalized for SMS: "${custPhoneNormalized}"`,
      '',
      custPhoneNormalized ? '✅ Customer phone lookup successful' : '❌ Customer phone lookup failed'
    ].join('\n');
    
    console.log(summary);
    SpreadsheetApp.getActive().toast(summary);
    
  } catch (error) {
    console.error('Customer phone lookup test error:', error);
    SpreadsheetApp.getActive().toast(`❌ Test error: ${error.message}`);
  }
}

// Debug function to test nearby measurements
function testNearbyMeasurements_() {
  try {
    console.log('🧪 Testing nearby measurements function...');
    
    // Test with a sample address
    const testAddress = '123 Main St, New York, NY';
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    console.log(`🧪 Test parameters: address="${testAddress}", startDate=${today.toDateString()}, daysForward=14, takeN=3`);
    
    const result = computeNearestMeasurements_(testAddress, today, 14, 3, 'Test Customer');
    
    console.log('🧪 Test result:', result);
    
    if (result && result.length > 0) {
      console.log('✅ Test successful - found nearby measurements');
      SpreadsheetApp.getUi().alert('Test Successful', `Found ${result.length} nearby measurements:\n\n${result.join('\n\n')}`, SpreadsheetApp.getUi().ButtonSet.OK);
    } else {
      console.log('⚠️ Test completed but no nearby measurements found');
      SpreadsheetApp.getUi().alert('Test Completed', 'No nearby measurements found. Check console logs for details.', SpreadsheetApp.getUi().ButtonSet.OK);
    }
    
  } catch (error) {
    console.error('❌ Test failed:', error);
    SpreadsheetApp.getUi().alert('Test Failed', `Error: ${error.message}`, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}
