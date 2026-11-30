# Gonzales Drinking Water - Inventory Monitoring System
## Deployment Guide

### Choose Your Platform

| Platform | Config File | Best For |
|----------|-------------|----------|
| **Netlify** | `netlify.toml` | Simpler setup, auto HTTPS, generous free tier |
| **Firebase** | `firebase.json` | Google ecosystem, custom domains |

Both work identically for this static-only app.

---

## Netlify Deployment (Recommended - Easier)

### Quick Deploy (Drag & Drop)

1. Go to https://app.netlify.com/drop
2. Drag the `web` folder onto the page
3. Done! You get a URL like `https://random-name.netlify.app`

### CLI Deploy (Better for Updates)

```bash
# 1. Install Netlify CLI
npm install -g netlify-cli

# 2. Login (opens browser)
netlify login

# 3. Initialize (first time only)
cd C:\Users\wilki\Refilling station\web
netlify init
# When prompted:
# ? What would you like to do? Create & configure a new site
# ? Team: [your team]
# ? Site name: gonzales-inventory (or leave blank for random)
# ? Build command: (leave empty - no build)
# ? Output folder: .

# 4. Deploy
netlify deploy --prod
```

### Or Connect to Git (Auto-deploy on push)

1. Push this folder to GitHub
2. In Netlify dashboard: "Add new site" → "Import from Git"
3. Select repo → Deploy settings auto-detected from `netlify.toml`
4. Done - every push deploys automatically

---

### Netlify Config (`netlify.toml`) Key Settings

- **No build step** - static files served directly
- **SPA rewrite** - all routes → `/index.html` (hash routing works)
- **Headers** - proper caching for JS/CSS, no-cache for HTML
- **HTTPS** - automatic (required for File System Access API)

---

## Firebase Hosting Deployment

### Initial Setup (Run Once)

```bash
# 1. Install Firebase CLI globally
npm install -g firebase-tools

# 2. Login to Firebase (opens browser)
firebase login

# 3. Initialize Firebase Hosting in this directory
#    (Select "Hosting" when prompted, choose existing project or create new)
firebase init hosting

# When prompted:
# ? What do you want to use as your public directory? .
# ? Configure as a single-page app (rewrite all urls to /index.html)? Yes
# ? Set up automatic builds and deploys with GitHub? No
# ? File index.html already exists. Overwrite? No
```

### Deploy to Firebase Hosting

```bash
# Deploy to production
firebase deploy

# Or deploy to a preview channel (for testing)
firebase hosting:channel:deploy preview
```

### Prerequisites

1. **Node.js** (v18+ recommended)
2. **Firebase CLI** installed globally
3. **Google account** for Firebase

---

### Initial Setup (Run Once)

```bash
# 1. Install Firebase CLI globally
npm install -g firebase-tools

# 2. Login to Firebase (opens browser)
firebase login

# 3. Initialize Firebase Hosting in this directory
#    (Select "Hosting" when prompted, choose existing project or create new)
firebase init hosting

# When prompted:
# ? What do you want to use as your public directory? .
# ? Configure as a single-page app (rewrite all urls to /index.html)? Yes
# ? Set up automatic builds and deploys with GitHub? No
# ? File index.html already exists. Overwrite? No
```

---

### Deploy to Firebase Hosting

```bash
# Deploy to production
firebase deploy

# Or deploy to a preview channel (for testing)
firebase hosting:channel:deploy preview
```

---

### Project Structure for Hosting

```
web/
├── index.html          # Redirects to welcome.html (entry point)
├── welcome.html        # Landing page
├── app.html            # Main app (SPA with hash routing)
├── app-online.js       # Online mode logic
├── storage-online.js   # IndexedDB storage
├── online-excel.js     # Excel file handling (File System Access API)
├── inventory.js        # Inventory logic (shared)
├── app.js              # localStorage storage (server mode)
├── api-client.js       # API client (server mode)
├── ui.js               # UI rendering
├── styles.css          # Styles
├── firebase.json       # Hosting config
├── .firebaserc         # Project config
├── data/               # (ignored - local Excel files)
├── backups/            # (ignored)
├── node_modules/       # (ignored)
└── screenshots/        # (ignored)
```

---

### Firebase Hosting Configuration

**firebase.json** key settings:
- **public**: `.` (entire web folder)
- **cleanUrls**: `true` (removes .html extension)
- **trailingSlash**: `false`
- **rewrites**: All routes → `index.html` (SPA support)
- **headers**: Proper caching for static assets

**Entry point**: `welcome.html` (via rewrite to `index.html`)

---

### Online Mode Behavior

When deployed to Firebase Hosting:

1. **Mode Detection**: App checks `/api/health` on load
   - If server responds → **Server Mode** (uses localStorage + server API)
   - If no server → **Online Mode** (IndexedDB + Excel file)

2. **Online Mode Features**:
   - Data stored in **IndexedDB** (per-browser, isolated per PC)
   - Excel file managed via **File System Access API** (Chrome/Edge)
   - **Connect Excel File** button to pick/create `.xlsx`
   - Auto-save after every operation
   - **Download fallback** for Firefox/Safari
   - Two PCs = two separate Excel files (complete isolation)

3. **Excel File Format**: Same as server version
   - Sheets: ITEM_MASTER, TRANSACTION_LOG, STOCK_BALANCE, PHYSICAL_COUNTS, AUDIT_LOG, SETTINGS
   - Formulas, column widths, frozen headers preserved
   - Auto-save after every operation

---

### Local Testing (Online Mode)

```bash
# Serve static files locally (no server.js)
npx serve . -l 8000

# Or use any static server
python -m http.server 8000
```

Then open `http://localhost:8000` - will auto-detect online mode.

---

### Running Tests

```bash
# Unit tests (Node.js)
node tests.js

# Online mode Playwright tests (requires Chromium)
node test-online.js

# All tests
RUN_ALL_TESTS.bat
```

---

### Multi-PC Isolation Test

The online mode test creates two browser contexts with different temp files:
- Context A (PC 1): Creates Excel file A, adds items, stock in/out
- Context B (PC 2): Creates Excel file B, adds different items
- **Assertion**: Entries in context B never appear in context A's file

---

### Cannot Verify Here (Run Yourself)

1. **Real File Picker**: `showOpenFilePicker` / `showSaveFilePicker` requires user interaction
2. **Firebase Deploy**: Requires your Google account and project
3. **Cross-browser testing**: Firefox/Safari need manual verification of download fallback

---

### Commands Summary

```bash
# 1. Login
firebase login

# 2. Initialize (first time only)
firebase init hosting

# 3. Deploy
firebase deploy

# 4. View deployed URL
# Output will show: https://gonzales-inventory.web.app
```

---

### Troubleshooting

**Build fails**: Check `firebase.json` syntax
**404 on refresh**: Ensure `rewrites` in `firebase.json` points to `index.html`
**CORS errors**: Ensure no `/api` rewrites in `firebase.json` (hosting only)
**File picker not working**: Must be HTTPS (Firebase provides) or localhost
**Excel not saving**: Check browser console for permission errors

---

### Security Notes

- **No API keys in code** - Firebase config is public by design
- **No database** - Firebase used for hosting only
- **Data isolation** - Each PC has its own IndexedDB + Excel file
- **No secrets** - No service account keys in repo