# Excel sales reporting and data quality

**Excel · MIS reporting · SUMIFS · COUNTIFS · PivotTables**

Can the monthly sales report be trusted? I traced a raw export through duplicate removal, promotion labeling and a line-by-line price check before building the dashboard. One order still needs a pricing review.

[Open the dashboard workbook](datasets/cleaned_dataset/Product_Sales_Cleaned.xlsx) · [Raw export](datasets/raw_file/Product-Sales_Raw.xlsx) · [Independent checks](verify.py)

![Excel sales dashboard with monthly, region, salesperson and product charts](images/Sales.png)

## What the workbook shows

| Metric | Result | Interpretation |
|---|---:|---|
| Recorded sales | ₹4,379,992.43 | Sum of TotalPrice across the cleaned rows, before any separate return adjustment |
| Orders | 1,500 | Unique order IDs after removing two duplicate rows |
| Units | 15,616 | Sum of Quantity |
| Returns | 372 of 1,500 | 24.8% of orders are flagged as returned. The export does not establish the refund value. |

## Audit trail

1. **Check the grain.** The raw file has 1,502 rows and 1,500 unique order IDs. Comparing every field identifies two exact duplicates. The cleaned file has one row per ID.
2. **Separate missing facts from labels.** Of 378 blank source cells, 370 occur in Promotion. The workbook treats those as “No Promotion”. This is a classification assumption. A missing promotion code alone cannot prove that no discount was offered.
3. **Keep incomplete dates visible.** The cleaned sheet has five missing or null source fields across Date, StoreLocation, CustomerName and ShippingCost. The missing date also leaves three derived time fields blank. That explains the eight cells in the cleaned sheet. A date-based monthly summary can omit one order.
4. **Check price arithmetic.** Recalculating quantity × unit price × (1 − discount) leaves a single ₹10.93 discrepancy beyond one paisa. Retain the reported total while investigating that row.

### Reproduce the price check

In a copy of Cleaned_Data, enter this formula in a spare column at row 2 and fill down. Column G is quantity, H is price, L is discount and O is the recorded amount.

```excel
=IF(ABS(G2*H2*(1-L2)-O2)>0.01,"Review","OK")
```

To compare region totals, put a region label in A2 of a summary sheet. SUMIFS ignores case, while other reporting tools can split the five inconsistent region labels into separate categories.

```excel
=SUMIFS(Cleaned_Data!$O$2:$O$1501,Cleaned_Data!$E$2:$E$1501,A2)
```

## Walk through the workbook

Open **MIS DashBoard** for the overview. Compare [region](images/Region%20Wise%20Analysis.png), [product](images/Product%20Analysis.png) and [salesperson](images/Sales%20Person%20Analysis.png) totals against the [KPI summary](images/KPI.png). Use the [monthly analysis](images/Month%20Wise%20Analysis.png) to investigate missing dates and the [pivot tables](images/Pivot%20Tables.png) to cross-check group totals.

The workbook runs in Excel without Python. For an independent audit run `python verify.py` with Python 3. The script reads the saved Excel values directly and leaves both workbooks unchanged. Recalculate and save the workbook in Excel after editing formulas before rerunning the checks.


---

**Katta Satya Chandra Kiran** · [Portfolio](https://kiran5814.github.io/) · [LinkedIn](https://www.linkedin.com/in/satya-chandra-kiran-katta-b49a84286)
