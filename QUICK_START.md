# PostFlow - Quick Start Guide

## What You Have

Your social media approval app is ready to deploy with SharePoint Excel integration. When you click "Export to SharePoint", it saves all approved/rejected posts to an Excel file in SharePoint.

---

## Quick Deploy Steps

### 1. Push to GitHub

```bash
# Initialize git (if not already done)
git init
git add .
git commit -m "PostFlow app with SharePoint integration"

# Create repo on GitHub, then:
git remote add origin https://github.com/YOUR_USERNAME/postflow-app.git
git branch -M main
git push -u origin main
```

### 2. Deploy to Netlify

1. Go to **netlify.com** → Log in
2. Click **"Add new site"** → **"Import an existing project"**
3. Choose **GitHub**
4. Select your `postflow-app` repository
5. Build settings (leave as default):
   - Build command: (empty)
   - Publish directory: `.`
6. Click **"Deploy"**

Your app is now live at `https://random-name.netlify.app`

### 3. Set Up Azure & SharePoint (First Time Only)

Follow the detailed instructions in `SETUP_INSTRUCTIONS.md`:

- Create Azure App Registration
- Grant Microsoft Graph API permissions
- Create SharePoint Excel file with headers
- Get Site ID

### 4. Add Environment Variables in Netlify

1. In Netlify dashboard → **Site settings** → **Environment variables**
2. Add these 5 variables:

```
AZURE_CLIENT_ID          = (from Azure)
AZURE_CLIENT_SECRET      = (from Azure)
AZURE_TENANT_ID          = (from Azure)
SHAREPOINT_SITE_ID       = (from Graph API)
SHAREPOINT_FILE_PATH     = /sites/YourSite/Shared Documents/PostFlow/PostFlowData.xlsx
```

3. Click **"Save"**
4. Redeploy the site (Netlify → Deploys → Trigger deploy → Deploy site)

---

## Testing

1. Open your Netlify app URL
2. Create a post → Submit for review
3. Switch to CEO tab → Approve/reject the post
4. Click **"📊 Export to SharePoint"** button (bottom left)
5. Check your SharePoint Excel file for the new row

---

## File Structure

```
postflow-app/
├── social_media_approval_app.html    # Main app (with export button)
├── netlify/
│   └── functions/
│       └── save-to-sharepoint.js     # Serverless function
├── package.json                       # Dependencies
├── netlify.toml                       # Netlify config
├── SETUP_INSTRUCTIONS.md              # Detailed Azure/SharePoint setup
└── SharePoint_Excel_Template.txt     # Excel file format
```

---

## What Data Gets Saved

For each approved/rejected post:
- Timestamp
- Post ID
- Platforms (LinkedIn, Instagram)
- Caption & image filename
- Manager name & 5 ratings
- CEO name, 5 ratings, & comments
- Final status (approved/rejected)
- Scheduled time (if set)

---

## Troubleshooting

**Export button shows "Network error"?**
- Check Netlify function logs: Site → Functions → save-to-sharepoint
- Verify environment variables are set correctly

**"Permission denied" from Graph API?**
- Admin consent not granted in Azure
- Check app has `Sites.ReadWrite.All` and `Files.ReadWrite.All`

**"Table1 not found"?**
- Excel file must be formatted as a Table (Insert → Table)
- Table name must be exactly "Table1"

---

## Need Help?

See `SETUP_INSTRUCTIONS.md` for full details on Azure app registration and SharePoint configuration.
