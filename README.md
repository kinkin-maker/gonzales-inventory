# Gonzales Drinking Water - Inventory Monitoring System (Web Version)

A web-based inventory monitoring system for Gonzales Drinking Water - Arpili Branch, Balamban, Cebu with **Excel (.xlsx) as the real database**.

## Architecture

- **Frontend**: Pure HTML/CSS/JavaScript (no build step)
- **Backend**: Node.js + Express + ExcelJS
- **Database**: Single `GonzalesInventory.xlsx` file with real Excel tables and formulas
- **Fallback**: localStorage when server unreachable

## Scope (Matches Paper Exactly - 12 Items)

### INPUT
1. **Item Information** - Item master (ID, description, category, unit, opening qty, reorder level, active/inactive)
2. **Stock-In Records** - Stock In form with item, quantity, reference, remarks
3. **Stock-Out Records** - Stock Out with movement type (Sold, Dispatched, Consumed, Transferred)
4. **Physical Counts** - Count entry per item with count date

### PROCESSING
5. **Input Validation** - Required fields, valid ItemID, numeric qty > 0, duplicate reference rejected, over-issue blocked unless admin override
6. **Transaction Recording** - Unique TransactionID, timestamp, user, append-only log
7. **Stock Calculation** - OnHand = Opening + IN - OUT ± ADJUST, from transaction log only
8. **Reorder Monitoring** - Flag REORDER when OnHand <= ReorderLevel

### OUTPUT
9. **Updated Stock Balances** - Stock Balance view + Dashboard
10. **Reorder Alerts** - Low-stock badges on dashboard and balance sheet
11. **Inventory Reports** - 4 reports with date/item filters, CSV/PDF export
12. **Variance Reports** - System balance vs physical count, variance, count date, adjustment reference

### Out of Scope (NOT Built)
- Customer orders, sales, payments, accounting, delivery, tax
- Unit Price, Unit Cost, Total Value, Total Cost, Currency settings

## Excel Database Structure

The `GonzalesInventory.xlsx` contains these sheets as real Excel tables:

| Sheet | Description |
|-------|-------------|
| `ITEM_MASTER` | Items with opening qty, reorder level, status |
| `TRANSACTION_LOG` | Append-only log: IN/OUT/ADJUST with movement types |
| `STOCK_BALANCE` | **Formulas**: OnHand = Opening + TotalIn - TotalOut + TotalAdjust |
| `USERS` | Password hashes (SHA-256 + salt) |
| `AUDIT_LOG` | Complete audit trail |
| `SETTINGS` | Business settings |

## Quick Start

### Windows
```cmd
start_server.bat
```
This runs `npm install && node server.js`

### Manual
```bash
cd web
npm install
node server.js
```

Then open: **http://localhost:8000**

## Features

- **Role-based access**: Admin, Staff, Viewer
- **SHA-256 salted password hashing** (Web Crypto API)
- **Account lockout** after 3 failed attempts
- **Force password change** on first login for admin
- **Excel file locking handling** - retries with clear messages
- **Atomic writes** - temp file + rename, never corrupts workbook
- **Auto backup** on server start to `web/data/backups/`
- **Responsive design** - mobile-first with sidebar drawer
- **Light/Dark theme** - saved in localStorage
- **Print-friendly** - CSS print styles for reports
- **CSV export** - all reports and logs
- **Backup/Restore** - Download Excel file, JSON backup, CSV exports
- **localStorage fallback** - works offline when server unreachable

## Default Login

| Username | Password | Role |
|----------|----------|------|
| admin | admin123 | Admin |

**First login requires password change.**

## Project Structure

```
web/
├── index.html          # Main app (welcome + shell)
├── styles.css          # Design system with CSS custom properties
├── server.js           # Express + ExcelJS backend
├── api-client.js       # Server-first API with localStorage fallback
├── ui.js               # UI rendering and event handling
├── tests.js            # Unit tests (Node + browser)
├── tests.html          # In-browser test runner
├── start_server.bat    # Windows launcher (npm install && node server.js)
├── package.json        # Dependencies
├── data/
│   ├── GonzalesInventory.xlsx      # Main database
│   └── backups/                    # Auto backups on startup
└── screenshots/                    # Playwright screenshots
```

## Running Tests

### In Browser
Open `tests.html` and click "Run All Tests"

### In Node.js (Headless)
```bash
cd web
node tests.js
```

Expected output:
```
============================================================
TEST SUMMARY
============================================================
Total: 21
Passed: 21
Failed: 0
Pass Rate: 100.00%
```

## Test Coverage

| Category | Tests |
|----------|-------|
| Authentication | A-01 to A-06 (lockout, unlock, roles, force pwd change) |
| Paper TC-01 | Valid Stock-In |
| Paper TC-02 | Valid Stock-Out with movement type |
| Paper TC-03 | Blank field rejected |
| Paper TC-04 | Zero/negative quantity rejected |
| Paper TC-05 | Over-issue blocked / admin override |
| Paper TC-06 | Duplicate reference rejected |
| Paper TC-07 | Low stock boundary (REORDER at OnHand <= ReorderLevel) |
| Paper TC-08 | Physical count variance creates ADJUST |
| Paper TC-09 | Transaction log filter (item, date, movement) |
| Paper TC-10 | Backup/restore, CSV export |
| Additional | Item Master CRUD, Stock Calculation, Reports, Dashboard |
| Server | Excel read/write, locked file retry, backup/restore |

## Excel Database Details

### ITEM_MASTER
| Column | Type |
|--------|------|
| id | String |
| itemCode | String (unique) |
| description | String |
| category | String (Gallons/Containers/Accessories/Supplies/Others) |
| unit | String (pcs/gal/L/box/pack/set) |
| openingQty | Integer |
| reorderLevel | Integer |
| status | String (Active/Inactive/Discontinued) |
| createdAt | ISO Date |

### TRANSACTION_LOG (Append-only)
| Column | Type |
|--------|------|
| id | String |
| timestamp | ISO Date |
| itemId | String (FK) |
| itemCode | String |
| type | String (IN/OUT/ADJUST) |
| movementType | String (Sold/Dispatched/Consumed/Transferred/Adjustment/Opening) |
| quantity | Integer |
| reference | String |
| remarks | String |
| userId | String |
| username | String |

### STOCK_BALANCE (Recalculated on every write)
| Column | Type |
|--------|------|
| itemId | String |
| itemCode | String |
| description | String |
| category | String |
| unit | String |
| openingQty | Integer |
| totalIn | Integer |
| totalOut | Integer |
| totalAdjust | Integer |
| onHand | Integer (formula: Opening + In - Out + Adjust) |
| reorderLevel | Integer |
| status | String (OK/REORDER) |

### USERS
| Column | Type |
|--------|------|
| id | String |
| username | String (unique) |
| passwordHash | String (SHA-256 hex) |
| salt | String (hex) |
| role | String (admin/staff/viewer) |
| status | String (Active/Locked/Inactive) |
| failedAttempts | Integer |
| forcePasswordChange | Boolean |
| createdAt | ISO Date |
| lastLogin | ISO Date |

## Backup & Restore

### Download Excel File
- **Backup page** → "Download Excel File (.xlsx)"
- Gets the actual `GonzalesInventory.xlsx` with all formulas

### Download JSON Backup
- **Backup page** → "Download JSON Backup"
- Complete data export for version control

### Restore from Excel
- **Backup page** → "Restore from Excel File"
- Upload `.xlsx`, validates structure, overwrites data

### Restore from JSON
- **Backup page** → "Restore from JSON Backup"
- Upload `.json`, validates structure, overwrites data

### CSV Exports
- Items, Transactions, Stock Balance, Activity Log

## Deployment

### Local Development
```bash
cd web
npm install
node server.js
```

### Production (PM2)
```bash
npm install -g pm2
pm2 start server.js --name gonzales-inventory
pm2 save
pm2 startup
```

### Docker
```dockerfile
FROM node:20-alpine
WORKDIR /app
COPY package*.json ./
RUN npm ci --only=production
COPY . .
EXPOSE 8000
CMD ["node", "server.js"]
```

### Static Hosting (Frontend Only)
The frontend can be deployed to Netlify/Vercel/GitHub Pages, but the Excel backend requires a Node.js server.

## Browser Support

- Chrome 60+
- Firefox 55+
- Safari 11+
- Edge 79+
- Requires `crypto.subtle` and `fetch` (all modern browsers)

## Data Storage

**Server**: `web/data/GonzalesInventory.xlsx` (single source of truth)
**Fallback**: localStorage keys:
- `gwi_users`, `gwi_items`, `gwi_transactions`, `gwi_activity_log`, `gwi_settings`, `gwi_session`, `gwi_theme`

## Development

### Adding a New Module
1. Add nav item to `NAV_ITEMS` in `ui.js`
2. Add render function `renderYourModule()` in `ui.js`
3. Add case in `renderPage()` switch
4. Add API endpoints in `server.js`
5. Add API methods in `api-client.js`

### Testing Server API
```bash
cd web
node tests.js
```

### Playwright E2E Tests
```bash
cd web
npm install playwright
npx playwright install
# Create test script and run
npx playwright test
```

Screenshots saved to `web/screenshots/`.

---

## License

Internal use only - Gonzales Drinking Water, Arpili Branch