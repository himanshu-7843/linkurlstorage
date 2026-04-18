function doPost(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const action = e.parameter.action;

    if (action === 'addLink') {
      const title = e.parameter.title || '';
      const url = e.parameter.url || '';
      const tags = e.parameter.tags || '';
      const dateAdded = new Date().toISOString();
      const id = Date.now().toString();

      // Append row: ID, Title, URL, Tags, Date
      sheet.appendRow([id, title, url, tags, dateAdded]);

      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', 
        message: 'Link added successfully' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    return ContentService.createTextOutput(JSON.stringify({ 
      status: 'error', 
      message: 'Invalid POST action' 
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ 
      status: 'error', 
      message: error.toString() 
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const action = e.parameter.action;

    if (action === 'searchLinks') {
      const query = (e.parameter.query || '').toLowerCase();
      const data = sheet.getDataRange().getValues();
      
      const results = [];
      // Assuming row 1 is header
      for (let i = 1; i < data.length; i++) {
        const row = data[i];
        const id = row[0];
        const title = row[1];
        const url = row[2];
        const tags = row[3];
        const dateAdded = row[4];

        // If query is empty, return all. Otherwise, check title and tags.
        if (!query || title.toString().toLowerCase().includes(query) || tags.toString().toLowerCase().includes(query)) {
          results.push({
            id: id,
            title: title,
            url: url,
            tags: tags,
            dateAdded: dateAdded
          });
        }
      }

      // Return recent links first
      results.reverse();

      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', 
        data: results 
      })).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ 
      status: 'error', 
      message: 'Invalid GET action' 
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ 
      status: 'error', 
      message: error.toString() 
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// Add CORS headers by returning JSONP if needed, but since we use standard fetch from frontend, Google Apps Script redirects. 
// For CORS, Google requires standard fetch with no-cors or standard text output which JS handles.
// Note: Web app deployments must be executed as "Me" and accessible to "Anyone".
