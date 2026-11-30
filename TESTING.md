# Gonzales Drinking Water - Inventory Monitoring System
## Manual Testing Checklist

### Prerequisites
- [ ] Run `START_SYSTEM.bat` - starts server and opens browser
- [ ] Verify welcome page loads at http://localhost:8000

---

### Test Flow

#### 1. Welcome Page
- [ ] Open http://localhost:8000
- [ ] **Expected**: Welcome page with logo (max 120px), "Gonzales Drinking Water", "Arpili Branch, Balamban, Cebu", "Inventory Monitoring System"
- [ ] **Expected**: "Enter System" link/button visible
- [ ] Click "Enter System"
- [ ] **Expected**: Navigates to `app.html#dashboard`, sidebar visible on left, main view shows Dashboard

#### 2. Dashboard
- [ ] **Expected**: KPI cards show: Total Items (4), Low Stock Alerts (0), Total On-Hand (630), Last Refresh timestamp
- [ ] **Expected**: Low Stock table empty (no REORDER items)
- [ ] **Expected**: Recent Movements table shows 3 seed transactions (IN-001, OUT-001, IN-002)

#### 3. Add Item
- [ ] Click "Item Master" in sidebar
- [ ] Click "Add Item" button
- [ ] Fill form:
  - Item Code: `TEST-MANUAL`
  - Description: `Manual Test Item`
  - Category: `Gallons`
  - Unit: `gal`
  - Opening Qty: `20`
  - Reorder Level: `5`
- [ ] Click Save
- [ ] **Expected**: Item appears in table, toast "Saved to Excel at..."
- [ ] Open `web\data\GonzalesInventory.xlsx` → ITEM_MASTER sheet → verify row exists

#### 4. Stock In (Delivery)
- [ ] Click "Stock In" in sidebar
- [ ] Select item `TEST-MANUAL`
- [ ] Quantity: `10`
- [ ] Reference: `MANUAL-IN-001`
- [ ] Click Post
- [ ] **Expected**: Toast "Saved to Excel at..."
- [ ] Open Excel → TRANSACTION_LOG → verify new row: type=IN, qty=10, ref=MANUAL-IN-001
- [ ] Check Stock Balance → TEST-MANUAL OnHand should be 30 (20 + 10)

#### 5. Stock Out (Sale)
- [ ] Click "Stock Out" in sidebar
- [ ] Select item `TEST-MANUAL`
- [ ] Quantity: `3`
- [ ] Movement Type: `Sold`
- [ ] Reference: `MANUAL-OUT-001`
- [ ] Click Post
- [ ] **Expected**: Toast "Saved to Excel at..."
- [ ] Open Excel → TRANSACTION_LOG → verify new row: type=OUT, qty=3, ref=MANUAL-OUT-001
- [ ] Check Stock Balance → TEST-MANUAL OnHand should be 27 (30 - 3)

#### 6. Over-Issue (Must Be Blocked)
- [ ] Click "Stock Out" in sidebar
- [ ] Select item `TEST-MANUAL`
- [ ] Quantity: `1000` (exceeds on-hand 27)
- [ ] Movement Type: `Sold`
- [ ] Reference: `MANUAL-OVER-001`
- [ ] Click Post
- [ ] **Expected**: Red error toast "Insufficient stock. Available: 27, Requested: 1000"
- [ ] **Expected**: NO transaction created in Excel

#### 7. Physical Count with Variance
- [ ] Click "Physical Count" in sidebar
- [ ] For `TEST-MANUAL` row:
  - System Qty: shows 27
  - Physical Qty: enter `20` (variance = -7)
  - Count Date: today's date
  - Reference: `PC-MANUAL-001`
- [ ] Click "Post" button
- [ ] **Expected**: Toast "Saved to Excel at..."
- [ ] Open Excel → TRANSACTION_LOG → verify ADJUST row: qty=-7, ref=PC-MANUAL-001, remarks mention "Physical count reconciliation"
- [ ] Open Excel → PHYSICAL_COUNTS → verify row: System=27, Physical=20, Variance=-7
- [ ] Check Stock Balance → TEST-MANUAL OnHand should be 20

#### 8. Stock Balance View
- [ ] Click "Stock Balance" in sidebar
- [ ] **Expected**: Table shows all 5 items with columns: Code, Description, Category, Unit, Opening, Total In, Total Out, Total Adjust, On Hand, Reorder Level, Status
- [ ] **Expected**: Totals are correct:
  - 5GAL-PUR: Opening=100, In=50, Out=20, Adjust=0, OnHand=130
  - 5GAL-EMP: Opening=50, In=50, Out=0, Adjust=0, OnHand=100
  - CAP-5GAL: Opening=200, In=0, Out=0, Adjust=0, OnHand=200
  - SEAL-5GAL: Opening=200, In=0, Out=0, Adjust=0, OnHand=200
  - TEST-MANUAL: Opening=20, In=10, Out=3, Adjust=-7, OnHand=20

#### 9. Variance Report
- [ ] Click "Reports" in sidebar
- [ ] Select "Variance Report"
- [ ] **Expected**: Table shows the physical count just performed:
  - Item: TEST-MANUAL
  - System Qty: 27
  - Physical Qty: 20
  - Variance: -7
  - Adjustment Ref: PC-MANUAL-001
  - Count Date: today

#### 10. Export CSV (Transactions)
- [ ] Click "Backup/Restore" in sidebar
- [ ] Click "Export Transactions CSV"
- [ ] Open downloaded file
- [ ] **Expected**: CSV contains all transactions including:
  - Seed transactions (IN-001, OUT-001, IN-002)
  - Manual test transactions (MANUAL-IN-001, MANUAL-OUT-001, PC-MANUAL-001)
  - Each row has: id, timestamp, itemCode, type, movementType, quantity, reference, remarks, username

#### 11. Verify Excel Database
- [ ] Open `web\data\GonzalesInventory.xlsx` in Excel
- [ ] **ITEM_MASTER**: 5 rows (4 seed + 1 manual)
- [ ] **TRANSACTION_LOG**: 7+ rows (3 seed + 4 manual)
- [ ] **STOCK_BALANCE**: 5 rows with correct calculated totals
- [ ] **PHYSICAL_COUNTS**: 1 row (PC-MANUAL-001)
- [ ] **AUDIT_LOG**: Entries for all operations

#### 12. Backup & Restore
- [ ] Click "Backup/Restore" in sidebar
- [ ] Click "Download JSON Backup"
- [ ] Verify file downloads
- [ ] Click "Restore from JSON Backup" → select the downloaded file
- [ ] **Expected**: "Backup restored successfully" toast
- [ ] Verify data unchanged in all sheets

---

### Pass Criteria
All 12 steps above must complete with expected results. Any deviation = FAIL.