# SharePoint Excel Integration Setup

## 1. Create Azure App Registration

1. Go to **Azure Portal** → **Azure Active Directory** → **App registrations**
2. Click **New registration**
   - Name: `PostFlow SharePoint Integration`
   - Supported account types: **Accounts in this organizational directory only**
   - Redirect URI: Leave blank for now
   - Click **Register**

3. Note down:
   - **Application (client) ID**
   - **Directory (tenant) ID**

4. **Create Client Secret:**
   - Go to **Certificates & secrets** → **New client secret**
   - Description: `PostFlow Secret`
   - Expires: 24 months
   - Click **Add**
   - **COPY THE SECRET VALUE NOW** (you won't see it again)

5. **API Permissions:**
   - Go to **API permissions** → **Add a permission**
   - Choose **Microsoft Graph** → **Application permissions**
   - Add these permissions:
     - `Sites.ReadWrite.All`
     - `Files.ReadWrite.All`
   - Click **Grant admin consent** (requires admin)

---

## 2. Create SharePoint Excel File

1. Go to your **SharePoint site** (e.g., `https://sigmacylinders.sharepoint.com/sites/YourSite`)
2. Create a folder called `PostFlow` in **Documents**
3. Upload a new Excel file named `PostFlowData.xlsx` with these columns in Sheet1:

| Timestamp | PostID | Platform | Caption | ImageName | ManagerName | ManagerRating_Clarity | ManagerRating_Tone | ManagerRating_Visual | ManagerRating_Timing | ManagerRating_Value | CEOName | CEORating_Clarity | CEORating_Tone | CEORating_Visual | CEORating_Timing | CEORating_Value | CEOComment | Status | ScheduledTime |
|-----------|--------|----------|---------|-----------|-------------|----------------------|-------------------|---------------------|---------------------|-------------------|---------|------------------|----------------|-----------------|-----------------|----------------|------------|--------|---------------|

(Just create the headers in Row 1, leave the rest empty)

4. Note down:
   - **Site ID** or **Site URL**: `https://sigmacylinders.sharepoint.com/sites/YourSite`
   - **File path**: `/sites/YourSite/Shared Documents/PostFlow/PostFlowData.xlsx`

---

## 3. Find Your SharePoint Site ID

**Option A: Via Graph Explorer (easiest)**
1. Go to https://developer.microsoft.com/en-us/graph/graph-explorer
2. Sign in with your work account
3. Run this query:
   ```
   GET https://graph.microsoft.com/v1.0/sites/{your-domain}.sharepoint.com:/sites/YourSiteName
   ```
   Replace `{your-domain}` with your tenant name (e.g., `sigmacylinders`)
   Replace `YourSiteName` with your site name

4. Copy the `id` field from the response (format: `{hostname},{siteid},{webid}`)

**Option B: Via PowerShell**
```powershell
Connect-PnPOnline -Url "https://sigmacylinders.sharepoint.com/sites/YourSite" -Interactive
Get-PnPSite | Select Id
```

---

## 4. Configure Netlify Environment Variables

In your Netlify site:
1. Go to **Site settings** → **Environment variables**
2. Add these variables:

| Variable Name | Value |
|---------------|-------|
| `AZURE_CLIENT_ID` | (from step 1.3) |
| `AZURE_CLIENT_SECRET` | (from step 1.4) |
| `AZURE_TENANT_ID` | (from step 1.3) |
| `SHAREPOINT_SITE_ID` | (from step 3) |
| `SHAREPOINT_FILE_PATH` | `/sites/YourSite/Shared Documents/PostFlow/PostFlowData.xlsx` |

---

## 5. Deploy to Netlify

1. Push your repo to GitHub with:
   - `/netlify/functions/save-to-sharepoint.js` (the function file)
   - `social_media_approval_app.html` (updated HTML)

2. In Netlify dashboard:
   - **Add new site** → **Import from Git**
   - Select your repo
   - Build settings: leave blank (static site)
   - **Deploy**

3. Once deployed, test by:
   - Opening the app
   - Creating a post
   - Submitting for review
   - CEO approving it
   - Click **"Export All Data to SharePoint"** button

---

## Testing

Test the Microsoft Graph API connection before deploying:
```bash
# Get access token
curl -X POST https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token \
  -d "client_id={CLIENT_ID}" \
  -d "client_secret={CLIENT_SECRET}" \
  -d "scope=https://graph.microsoft.com/.default" \
  -d "grant_type=client_credentials"

# Test file access (use the token from above)
curl -H "Authorization: Bearer {ACCESS_TOKEN}" \
  "https://graph.microsoft.com/v1.0/sites/{SITE_ID}/drive/root:/PostFlow/PostFlowData.xlsx"
```

---

## Troubleshooting

**Permission denied?**
- Check admin consent was granted in Azure
- Verify app has `Sites.ReadWrite.All` and `Files.ReadWrite.All`

**File not found?**
- Verify the file path is correct (case-sensitive)
- Make sure the Excel file exists in SharePoint
- Check the Site ID is correct

**Function timeout?**
- Netlify free tier functions timeout after 10 seconds
- For large data exports, consider batching or upgrading

---

**Need help?** Message me with the error from Netlify function logs.
