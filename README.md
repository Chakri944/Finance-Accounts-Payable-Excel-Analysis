# Finance & Accounts Payable Analytics (Excel)

## 📌 Project Overview
An end-to-end Accounts Payable (AP), Budget Variance, Vendor Concentration, and Equipment Loan Sensitivity analysis built in Microsoft Excel (`Finance_Solo_Sri_Chakradhar_Reddy.xlsx`) across 915 invoice records and 60 master vendors.

- **Workbook Sheets:** `Invoices`, `Summary`, `Vendors`, `Budget`, `Slabs`, `AgingBuckets`, `Setup`
- **Report Cutoff Date:** December 31, 2025
- **Key Excel Techniques Used:** Data Cleaning (`TRIM`, `PROPER`), Duplicate Detection (`COUNTIFS`), `XLOOKUP` / `INDEX-MATCH`, `SUMIFS`, Aging Buckets, Early-Payment Discount Slabs, `PMT`, `Goal Seek`, and One-Variable Data Tables.

---

## 🔍 Audit & Control Findings (Data Cleaning & Validation)
| Control Metric | Value | Notes |
| :--- | :--- | :--- |
| **Total Raw Invoices** | 915 | Total gross invoice exposure: ₹3,27,63,020 |
| **Duplicate Invoices** | 15 | Pre-GST duplicate exposure of **₹6,44,140** (excluded from all post-Task 3 spend totals) |
| **Clean Non-Duplicate Invoices** | 900 | Net annual pre-GST spend: **₹3,21,18,880** |
| **Unknown Vendor Invoices** | 7 | Vendor IDs missing from the `Vendors` master table |
| **Early-Payment Discounts** | ₹2,975 | Earned across **7 invoices** (1% slab: paid ≤10 days, ₹25k–₹74.9k); 893 invoices at 0% |

---

## ⏳ Accounts Payable Aging Summary
| Aging Bucket | Invoice Count | Amount (₹) |
| :--- | :---: | :---: |
| **Not due** | 77 | ₹26,88,870 |
| **1–30 days** | 32 | ₹11,74,600 |
| **31–60 days** | 39 | ₹13,80,380 |
| **61–90 days** | 28 | ₹14,00,940 |
| **90+ days** | 27 | ₹10,55,400 |
| **Paid** | 712 | ₹2,50,62,830 |
| **Total** | **915** | **₹3,27,63,020** |

---

## 📊 Department Spend vs. Annual Budget & Quarterly Breakdown

### Annual Budget Variance (Excl. Duplicates)
| Department | Annual Spend (₹) | Annual Budget (₹) | Variance % | Status |
| :--- | :---: | :---: | :---: | :--- |
| **Sales** | ₹69,35,100 | ₹71,73,000 | -3.32% | Under Budget |
| **Operations** | ₹67,29,790 | ₹69,58,000 | -3.28% | Under Budget |
| **Marketing** | ₹66,46,560 | ₹69,45,000 | -4.30% | Under Budget |
| **IT** | ₹61,38,810 | ₹59,41,000 | +3.33% | **Over Budget** |
| **Finance** | ₹28,40,430 | ₹29,20,000 | -2.73% | Under Budget |
| **HR** | ₹28,28,190 | ₹27,12,000 | +4.28% | **Over Budget** |
| **Total** | **₹3,21,18,880** | **₹3,26,49,000** | **-1.62%** | **Overall Under Budget** |

### Quarterly Spend by Department (Excl. Duplicates)
| Department | Q1 (Jan–Mar) | Q2 (Apr–Jun) | Q3 (Jul–Sep) | Q4 (Oct–Dec) | Grand Total (₹) |
| :--- | :---: | :---: | :---: | :---: | :---: |
| **Marketing** | ₹12,62,800 | ₹18,26,360 | ₹15,75,760 | ₹19,81,640 | ₹66,46,560 |
| **Operations** | ₹13,48,120 | ₹14,33,630 | ₹22,84,850 | ₹16,63,190 | ₹67,29,790 |
| **IT** | ₹12,90,200 | ₹16,96,710 | ₹18,71,380 | ₹12,80,520 | ₹61,38,810 |
| **HR** | ₹5,31,690 | ₹7,91,230 | ₹9,07,680 | ₹5,97,590 | ₹28,28,190 |
| **Finance** | ₹7,33,770 | ₹6,35,560 | ₹10,88,530 | ₹3,82,570 | ₹28,40,430 |
| **Sales** | ₹14,29,010 | ₹19,20,100 | ₹18,54,490 | ₹17,31,500 | ₹69,35,100 |
| **Total** | **₹65,95,590** | **₹83,03,590** | **₹95,82,690** | **₹76,37,010** | **₹3,21,18,880** |

### Monthly Spend vs. Cumulative Budget Tracking
- Cumulative spend remained **consistently below cumulative budget across all 12 months** (ending Month 12 at **₹3,21,18,880** cumulative spend vs. **₹3,26,49,000** cumulative budget, saving **₹5,30,120** overall).
- Peak spending occurred in **Q3 (₹95,82,690)**, led by June (₹32,53,630) and July (₹32,37,350).

---

## 🏦 Equipment Loan Analysis, Goal Seek & Sensitivity (`Setup` Sheet)
- **Loan Parameters:** Principal = **₹12,00,000** | Annual Interest Rate = **11%** | Tenure = **36 months**
- **Monthly EMI (`PMT`):** **₹39,286.46**
- **Goal Seek Result (Target EMI = ₹30,000):** Maximum affordable principal is **₹9,16,346.23**

### Tenure Sensitivity (One-Variable Data Table)
| Tenure (Months) | Monthly EMI (₹) |
| :---: | :---: |
| 12 | ₹1,06,057.99 |
| 24 | ₹55,929.41 |
| **36 (Base)** | **₹39,286.46** |
| 48 | ₹31,014.63 |
| 60 | ₹26,090.91 |

---

## 🏆 Top 5 Vendors & Procurement Recommendations
| Rank | Vendor Name | Total Spend (₹) | Share of Spend |
| :---: | :--- | :---: | :---: |
| 1 | **JetSet Travels** | ₹9,99,590 | 3.13% |
| 2 | **Apex Print Works Services** | ₹9,50,220 | 2.97% |
| 3 | **QuickPay Systems** | ₹9,40,690 | 2.94% |
| 4 | **QuickPay Systems India** | ₹9,26,080 | 2.90% |
| 5 | **Redwood Interiors** | ₹9,11,080 | 2.85% |
| — | **Top 5 Subtotal** | **₹47,27,660** | **14.79%** |

### Key Recommendations
1. **Vendor Consolidation:** Merge overlapping vendor entities (e.g., *QuickPay Systems* + *QuickPay Systems India* totaling ₹18.67L, and *Apex Print Works* + *Apex Print Works Services* totaling ₹14.13L) under master rate cards to unlock volume rebates and standardize payment terms to 45–60 days.
2. **AP Intake Controls:** Enforce automated invoice-number duplicate checks at entry to prevent **₹6,44,140** in duplicate billing and require vendor master onboarding before processing the **7 unknown-vendor** invoices.
3. **Working Capital & Discounts:** Prioritize clearing the **27 invoices overdue by 90+ days (₹10,55,400)** and schedule early payments within 10 days on high-value bills (≥₹25,000) to capture 1%–3% early-pay discounts (currently only ₹2,975 captured).
