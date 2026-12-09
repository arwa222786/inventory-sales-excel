<div align="center">

# 📦 Inventory & Sales Management Dashboard

**An Excel solution for tracking stock, sales, purchases and profit**

![Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![No Macros](https://img.shields.io/badge/Macros-None-blue?style=for-the-badge)
![License](https://img.shields.io/badge/License-MIT-yellow?style=for-the-badge)

</div>

---

## 📊 Dashboard Preview

![Dashboard](images/dashboard.png)

> The workbook interface is in Arabic.

## ✨ Features

- 🔄 Automatic stock balance and inventory value
- ⚠️ Alerts for reorder level and negative stock
- 🔽 Drop-down lists for product codes
- 📈 Monthly sales and profit trend
- 🏆 Top 5 products by profit

## 📌 Key Figures

| 💰 Total Sales | 📥 Purchases | 💵 Profit | 📊 Margin |
|:---:|:---:|:---:|:---:|
| **59,733** | **40,312** | **18,228** | **30.5%** |

## 🔍 Analysis

| Category | Sales | Profit | Margin |
|---|---:|---:|---:|
| Electronics | 40,204 | 10,416 | 25.9% |
| Accessories | 13,182 | 5,046 | 38.3% |
| Stationery | 6,346 | 2,765 | 43.6% |

**Insights**
- **Electronics** drive 67% of sales but have the lowest margin.
- **Laptops** are the most profitable product (23.5% of total profit).
- Sales peaked in **August 2026** (6,531) and were lowest in **February 2026** (2,229).
- **4 products** need restocking: printing paper, headphones, router and webcam.

**Recommendations**
- Promote accessories and stationery to improve the overall margin.
- Restock the four low items.
- Investigate the February drop before planning next year.

## 🗂️ Project Structure

```
├── inventory_sales.xlsx     # Main workbook: dashboard and formulas
├── data/
│   └── sample_data.xlsx     # Raw data: Products, Sales, Purchases
├── images/
│   └── dashboard.png
├── LICENSE
└── README.md
```

## 🛠️ Excel Skills Used

`SUMIFS` · `SUMPRODUCT` · `INDEX/MATCH` · `LARGE` · `IFERROR` · Data Validation · Conditional Formatting · Charts

## 🚀 How to Use

1. Download `inventory_sales.xlsx` and open it in Microsoft Excel.
2. Clear the sample entries in the yellow cells.
3. Enter your products, purchases and sales. The dashboard updates automatically.

**Capacity:** 100 products, 999 sales and 999 purchases.
**Note:** profit and purchase totals use each product's current cost price.

> ℹ️ All data is **fictional sample data** (December 2025 to November 2026), created for demonstration.

## 👩‍💻 Author

**Arwa Yousif**
