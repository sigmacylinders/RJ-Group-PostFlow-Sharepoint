const https = require('https');

/**
 * Netlify Function: Save post approval data to SharePoint Excel
 * 
 * Environment variables needed:
 * - AZURE_CLIENT_ID
 * - AZURE_CLIENT_SECRET
 * - AZURE_TENANT_ID
 * - SHAREPOINT_SITE_ID
 * - SHAREPOINT_FILE_PATH
 */

exports.handler = async (event) => {
  // CORS headers
  const headers = {
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Access-Control-Allow-Methods': 'POST, OPTIONS',
    'Content-Type': 'application/json'
  };

  // Handle preflight
  if (event.httpMethod === 'OPTIONS') {
    return { statusCode: 200, headers, body: '' };
  }

  if (event.httpMethod !== 'POST') {
    return {
      statusCode: 405,
      headers,
      body: JSON.stringify({ error: 'Method not allowed' })
    };
  }

  try {
    const posts = JSON.parse(event.body);

    // Validate environment variables
    const requiredEnvVars = [
      '8ea5ffd6-a221-4a2d-aee7-0512dabaaa5b',
      'nf18Q~Dd-si52-Ubht63pC6NTHmxHFpvdlDh5bkm',
      '776f4a14-19a7-47fa-a5d8-ae2061115db4',
      'https://lbsigmacylinders.sharepoint.com/sites/GroupIT',
      'https://lbsigmacylinders.sharepoint.com/:x:/r/sites/GroupIT/Shared%20Documents/PostFlow/PostFlowData.xlsx?d=w6f15eed4259a48478af79c5b63914575&csf=1&web=1&e=xQc1TC'
    ];

    for (const envVar of requiredEnvVars) {
      if (!process.env[envVar]) {
        return {
          statusCode: 500,
          headers,
          body: JSON.stringify({ error: `Missing environment variable: ${envVar}` })
        };
      }
    }

    // Get access token
    const token = await getAccessToken(
      process.env.AZURE_TENANT_ID,
      process.env.AZURE_CLIENT_ID,
      process.env.AZURE_CLIENT_SECRET
    );

    // Prepare rows for Excel
    const rows = posts.map(post => [
      new Date(post.createdAt).toISOString(),
      post.id,
      getPlatformsString(post.platforms),
      post.caption || '',
      post.imageName || '',
      post.managerName || '',
      post.ratings?.Clarity || 0,
      post.ratings?.Tone || 0,
      post.ratings?.Visual || 0,
      post.ratings?.Timing || 0,
      post.ratings?.Value || 0,
      post.ceoName || '',
      post.ceoRatings?.Clarity || 0,
      post.ceoRatings?.Tone || 0,
      post.ceoRatings?.Visual || 0,
      post.ceoRatings?.Timing || 0,
      post.ceoRatings?.Value || 0,
      post.ceoComment || '',
      post.status || '',
      post.scheduled ? new Date(post.scheduled).toISOString() : ''
    ]);

    // Append rows to Excel
    await appendToExcel(
      token,
      process.env.SHAREPOINT_SITE_ID,
      process.env.SHAREPOINT_FILE_PATH,
      rows
    );

    return {
      statusCode: 200,
      headers,
      body: JSON.stringify({ 
        success: true, 
        message: `${rows.length} row(s) saved to SharePoint`,
        count: rows.length
      })
    };

  } catch (error) {
    console.error('Error:', error);
    return {
      statusCode: 500,
      headers,
      body: JSON.stringify({ 
        error: error.message,
        details: error.response?.data || error.stack
      })
    };
  }
};

/**
 * Get Microsoft Graph API access token
 */
function getAccessToken(tenantId, clientId, clientSecret) {
  return new Promise((resolve, reject) => {
    const data = new URLSearchParams({
      client_id: clientId,
      client_secret: clientSecret,
      scope: 'https://graph.microsoft.com/.default',
      grant_type: 'client_credentials'
    }).toString();

    const options = {
      hostname: 'login.microsoftonline.com',
      path: `/${tenantId}/oauth2/v2.0/token`,
      method: 'POST',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded',
        'Content-Length': data.length
      }
    };

    const req = https.request(options, (res) => {
      let body = '';
      res.on('data', chunk => body += chunk);
      res.on('end', () => {
        if (res.statusCode === 200) {
          const json = JSON.parse(body);
          resolve(json.access_token);
        } else {
          reject(new Error(`Token request failed: ${res.statusCode} - ${body}`));
        }
      });
    });

    req.on('error', reject);
    req.write(data);
    req.end();
  });
}

/**
 * Append rows to Excel file in SharePoint
 */
function appendToExcel(token, siteId, filePath, rows) {
  return new Promise((resolve, reject) => {
    // Encode file path for URL
    const encodedPath = filePath.split('/').map(encodeURIComponent).join('/');
    
    const payload = JSON.stringify({
      values: rows
    });

    const options = {
      hostname: 'graph.microsoft.com',
      path: `/v1.0/sites/${siteId}/drive/root:${encodedPath}:/workbook/tables/Table1/rows/add`,
      method: 'POST',
      headers: {
        'Authorization': `Bearer ${token}`,
        'Content-Type': 'application/json',
        'Content-Length': Buffer.byteLength(payload)
      }
    };

    const req = https.request(options, (res) => {
      let body = '';
      res.on('data', chunk => body += chunk);
      res.on('end', () => {
        if (res.statusCode >= 200 && res.statusCode < 300) {
          resolve(JSON.parse(body));
        } else {
          reject(new Error(`Excel append failed: ${res.statusCode} - ${body}`));
        }
      });
    });

    req.on('error', reject);
    req.write(payload);
    req.end();
  });
}

/**
 * Helper: Convert platforms object to string
 */
function getPlatformsString(platforms) {
  if (!platforms) return '';
  const active = [];
  if (platforms.li) active.push('LinkedIn');
  if (platforms.ig) active.push('Instagram');
  return active.join(', ');
}
