var SPREADSHEET_ID = '15p0rKayPHZlj8hrFjroOUiVve_-wXHQUnEuB-tji-Eg';
var SHEET_NAME = 'Data';

/**
 * Entry point for GET requests.
 * Supports routing via ?action=getAll|getRecord|search.
 */
function doGet(e) {
  try {
    const action = (e.parameter.action || '').toString().trim();
    if (!action) {
      return sendResponse(e, { success: false, error: 'Missing action parameter' });
    }

    let result;
    switch (action) {
      case 'getAll':
        result = { success: true, data: getAllData() };
        break;
      case 'getRecord':
        result = { success: true, data: getRecordById(e.parameter.sno) };
        break;
      case 'search':
        result = { success: true, data: searchRecords({
          sno: e.parameter.sno,
          block: e.parameter.block,
          village: e.parameter.village
        }) };
        break;
      case 'updateRecord':
        // allow update via GET for JSONP/dev (suitable for local dev without CORS)
        const payload = {
          sno: e.parameter.sno,
          aadhaar: e.parameter.aadhaar,
          enrollment: e.parameter.enrollment,
          remark: e.parameter.remark
        };
        try {
          const updated = updateRecord(payload);
          result = { success: true, data: updated };
        } catch (err) {
          result = { success: false, error: err.message };
        }
        break;
      case 'createRecord':
        // allow create via GET for JSONP/dev
        const createPayload = {
          sno: e.parameter.sno,
          district: e.parameter.district,
          block: e.parameter.block,
          gp: e.parameter.gp,
          village: e.parameter.village,
          hof: e.parameter.hof,
          member: e.parameter.member,
          mobile: e.parameter.mobile,
          gender: e.parameter.gender,
          age: e.parameter.age,
          aadhaar: e.parameter.aadhaar,
          enrollment: e.parameter.enrollment,
          remark: e.parameter.remark
        };
        try {
          const created = createRecord(createPayload);
          result = { success: true, data: created };
        } catch (err) {
          result = { success: false, error: err.message };
        }
        break;
      default:
        result = { success: false, error: `Unknown action: ${action}` };
    }

    return sendResponse(e, result);
  } catch (error) {
    return sendResponse(e, { success: false, error: error.message || 'Internal server error' });
  }
}

/**
 * Entry point for POST requests.
 * Accepts JSON body with action and data payload.
 */
function doPost(e) {
  try {
    const payload = parseRequestBody(e);
    const action = (payload.action || '').toString().trim();

    if (!action) {
      return sendResponse(e, { success: false, error: 'Missing action in request body' });
    }

    switch (action) {
      case 'updateRecord':
        return sendResponse(e, { success: true, data: updateRecord(payload.data) });
      case 'createRecord':
        return sendResponse(e, { success: true, data: createRecord(payload.data) });
      default:
        return sendResponse(e, { success: false, error: `Unknown action: ${action}` });
    }
  } catch (error) {
    return sendResponse(e, { success: false, error: error.message || 'Internal server error' });
  }
}

/**
 * Send a response as JSON or JSONP when `callback` parameter is present.
 */
function sendResponse(e, payload) {
  const callback = e && e.parameter && e.parameter.callback;
  const text = JSON.stringify(payload);
  if (callback) {
    // Return a JS snippet calling the callback (JSONP)
    return ContentService
      .createTextOutput(`${callback}(${text})`)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(text)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Parse the incoming POST payload as JSON.
 */
function parseRequestBody(e) {
  if (!e || !e.postData || !e.postData.contents) {
    throw new Error('Request body is missing');
  }

  try {
    return JSON.parse(e.postData.contents);
  } catch (error) {
    throw new Error('Invalid JSON payload');
  }
}

/**
 * Returns a JSON response with proper headers.
 */
function buildJsonResponse(data, statusCode = 200) {
  return ContentService
    .createTextOutput(JSON.stringify({ success: true, data }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Returns a JSON error response with proper headers.
 */
function buildErrorResponse(message, statusCode = 400) {
  return ContentService
    .createTextOutput(JSON.stringify({ success: false, error: message }))
    .setMimeType(ContentService.MimeType.JSON);
}
