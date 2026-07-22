# Payout-Reconciliation
Seller Payout Reconciliation &amp; MIS Tracker, 5,000+ order reconciliation with Excel formulas, Power Query, and SQL validation
# Seller Payout Reconciliation & MIS Tracker

## Overview
An end-to-end reconciliation model matching **5,000+ order-level transactions** against seller payout records to identify unsettled, short-paid, and overpaid transactions. Demonstrates Advanced Excel (SUMIF, INDEX-MATCH, nested formulas), Power Query automation, and SQL validation.

## 📊 Project Structure
## 📈 Data Model

| Sheet | Rows | Purpose |
|-------|------|---------|
| **Orders** | 5,000 | Base order transactions (value, category, shipping) |
| **Returns** | ~500 | Refund records linked to orders |
| **Commission_Rates** | 6 | Commission % by category (Mobiles, Electronics, Fashion, Home, Beauty, Books) |
| **Payouts_Received** | 4,800 | Actual settlement records (deliberately includes defects) |
| **Seller_Lookup** | 50 | Aggregated seller summaries for quick analysis |

## 🎯 Defects Injected (Ground Truth)

These are **intentionally seeded** to test reconciliation accuracy:

| Defect Type | Count | Description |
|---|---|---|
| **Unsettled** | 250 | Orders with no payout row (5%) |
| **Short-paid** | ~150 | Payouts <95% of expected amount (~3%) |
| **Overpaid** | ~50 | Duplicate payout rows (1%) |
| **TAT Breach** | ~355 | Payouts >7 days after order (~8%) |

## ✅ Reconciliation Results

| Status | Count | % |
|---|---|---|
| **Matched** | 4,550 | 91% |
| **Short-paid** | 156 | 3.1% |
| **Unsettled** | 250 | 5% |
| **Overpaid** | 44 | 0.9% |
| **Grand Total** | 5,000 | 100% |

**Reconciliation Accuracy: 99%+** (differences due to floating-point rounding in Excel)

## 🛠️ Excel Formulas Used

### Column-Level Formulas
- **Refund_Amount (G):** `=IFERROR(SUMIF(Returns!$A:$A,$A2,Returns!$C:$C),0)`
  - Aggregates all refunds per order; handles 0 if none exist
  
- **Commission_% (H):** `=VLOOKUP(D2,Commission_Rates!$A:$B,2,FALSE)`
  - Matches category to commission rate
  
- **Expected_Payout (I):** `=E2-(E2*H2)-F2-G2`
  - Calculates: Order Value − Commission − Shipping − Refund
  
- **Amount_Received (J):** `=IFERROR(SUMIF(Payouts_Received!$A:$A,$A2,Payouts_Received!$C:$C),0)`
  - Sums ALL payouts per order (catches duplicate payouts)
  
- **Variance (K):** `=I2-J2`
  - Expected − Received (negative = overpaid, positive = short-paid)
  
- **Status (L):** `=IF(J2=0,"Unsettled",IF(ABS(K2)<1,"Matched",IF(K2>0,"Short-paid","Overpaid")))`
  - Classifies reconciliation status

### Seller Lookup (INDEX-MATCH)
- **Quick Search Panel:** Uses `INDEX(Seller_Lookup!$B:$B, MATCH(B60, Seller_Lookup!$A:$A, 0))`
  - Enables instant seller variance lookup without filtering

## 📊 Dashboards & Reports

1. **Pivot Table** (Orders sheet)
   - Counts by Status (Matched / Unsettled / Short-paid / Overpaid)
   - Bar chart visualization
   - Slicers for category and seller filtering

2. **Seller_Lookup Sheet**
   - Aggregated totals per seller (orders, expected, received, variance)
   - Quick search panel for instant seller reconciliation lookup

## 🗄️ SQL Validation

MySQL queries reproduce Excel results and demonstrate:
- Multi-table JOINs (Orders, Returns, Commission_Rates, Payouts_Received)
- CTEs (Common Table Expressions) for layered logic
- Window functions for ranking sellers by variance
- CASE statements for status classification

See `reconciliation_queries.sql` for full implementation.

## 🚀 How to Use

### Generate Fresh Data
```bash
python generate_payout_data.py
```
Outputs: `payout_reconciliation_raw.xlsx` with 4 sheets

### Add Formulas
1. Open `payout_reconciliation_raw.xlsx` in Excel
2. Go to **Orders** sheet
3. Add columns G–L with headers: Refund_Amount, Commission_%, Expected_Payout, Amount_Received, Variance, Status
4. Paste formulas from "Excel Formulas Used" section above into row 2
5. Copy down to all 5,000 rows

### Create Pivot Table
1. Select all data (Ctrl+A)
2. Insert → Pivot Table
3. Drag "Status" to Rows, "order_id" to Values (Count)
4. Verify counts match the Results table above

### Run SQL Queries
Load the four sheets into MySQL and execute queries in `reconciliation_queries.sql`

## 🎓 Technical Skills Demonstrated

- **Excel:** Advanced formulas (SUMIF, VLOOKUP, INDEX-MATCH, nested IF), Pivot Tables, Slicers, Data Validation
- **Data Cleaning:** Power Query (multi-source merge, error handling)
- **SQL:** JOINs, CTEs, Window Functions, CASE statements, aggregations
- **Python:** Pandas, random data generation, synthetic defect injection
- **Analytics:** Reconciliation logic, variance analysis, status classification

---

**Created:** July 2026  
**Data Volume:** 5,000 orders across 50 sellers, 6 categories  
**Tools:** Excel 365, Python 3.12, MySQL 8.0
