# Supply Chain Performance & S&OP Analytics

An Excel-based supply chain analytics project evaluating procurement performance, supplier reliability, order fulfillment, delivery efficiency and demand forecast accuracy across a simulated supply chain network.

The project applies supply chain performance metrics to identify operational inefficiencies and support Sales & Operations Planning (S&OP) decisions.

## Project Overview

| Parameter | Details |
|---|---|
| Purchase Orders | 640 |
| Suppliers | 5 |
| SKUs | 8 |
| Regions | 4 |
| Product Categories | 3 |
| Demand Forecast Records | 48 |
| Order Period | July – December 2024 |
| Latest Delivery Date | 18 January 2025 |
| Primary Tool | Microsoft Excel |
| Dataset | Simulated |

## Project Objectives

- Evaluate supplier reliability using On-Time In-Full (OTIF).
- Measure procurement fulfillment and quantity shortages.
- Analyze delivery deviations against promised delivery dates.
- Evaluate demand forecast accuracy using WAPE.
- Benchmark supplier and product category performance.
- Support data-driven procurement and S&OP decisions.

## Key Performance Indicators

| KPI | Result |
|---|---:|
| Total Purchase Orders | 640 |
| Fully Delivered Orders | 612 |
| Partially Delivered Orders | 28 |
| OTIF Orders | 567 |
| On-Time In-Full (OTIF) | 88.59% |
| On-Time Delivery | 92.66% |
| In-Full Rate | 95.63% |
| Fill Rate | 99.46% |
| Forecast Accuracy | 90.38% |
| Average Delivery Deviation | -0.07 days |
| Total Ordered Quantity | 719,878 |
| Total Delivered Quantity | 715,970 |
| Quantity Shortfall | 3,908 |

![KPI Summary](Screenshots/KPI_Summary.png)

## 1. Purchase Order Analysis

Analyzed 640 purchase orders across five suppliers, eight SKUs and four geographical regions.

The purchase order dataset includes:

- Purchase Order ID
- SKU and Supplier ID
- Order Date
- Promised and Actual Delivery Dates
- Ordered and Delivered Quantities
- Delivery Status
- Fill Rate
- Standard Lead Time
- Delivery Deviation
- OTIF Flag
- Product Category

Excel formulas and lookup functions were used to automate performance calculations and integrate supplier and product master data.

![Purchase Order Analysis](Screenshots/Purchase_Order_Data.png)

## 2. Supplier Performance Analysis

Evaluated supplier reliability using OTIF performance.

An order qualifies as OTIF when the complete ordered quantity is delivered on or before the promised delivery date.

| Supplier ID | Total Orders | OTIF Orders | OTIF % |
|---|---:|---:|---:|
| SUP001 | 125 | 114 | 91.20% |
| SUP002 | 125 | 106 | 84.80% |
| SUP003 | 119 | 105 | 88.24% |
| SUP004 | 136 | 121 | 88.97% |
| SUP005 | 135 | 121 | 89.63% |
| **Total** | **640** | **567** | **88.59%** |

### Key Findings

- SUP001 achieved the highest OTIF performance at 91.20%.
- SUP002 recorded the lowest OTIF performance at 84.80%.
- A performance gap of 6.40 percentage points was observed between the highest and lowest-performing suppliers.
- 73 purchase orders failed to meet OTIF requirements.

![Supplier Performance](Screenshots/Supplier_Performance.png)

## 3. Order Fulfillment & Category Analysis

Evaluated quantity fulfillment across three product categories.

| Category | Ordered Qty | Delivered Qty | Shortfall | Fill Rate |
|---|---:|---:|---:|---:|
| Finished Goods | 250,877 | 249,272 | 1,605 | 99.36% |
| Packaging | 182,921 | 182,298 | 623 | 99.66% |
| Raw Material | 286,080 | 284,400 | 1,680 | 99.41% |
| **Total** | **719,878** | **715,970** | **3,908** | **99.46%** |

### Key Findings

- Packaging achieved the highest fill rate of 99.66%.
- Raw Material recorded the largest quantity shortfall of 1,680 units.
- Finished Goods recorded the lowest fill rate of 99.36%.
- The overall network achieved a quantity fulfillment rate of 99.46%.

## 4. Demand Forecast Performance

Compared forecasted demand against actual demand across eight SKUs over a six-month period.

Weighted Absolute Percentage Error (WAPE) was used to evaluate forecast performance while accounting for differences in demand volume.

| Metric | Result |
|---|---:|
| SKUs Analyzed | 8 |
| Analysis Period | 6 Months |
| Forecast Records | 48 |
| WAPE | 9.62% |
| Forecast Accuracy | 90.38% |

The analysis supports demand planning reviews and provides visibility into forecast deviations across the product portfolio.

![Demand Forecast Analysis](Screenshots/Demand_Forecast.png)

## 5. Delivery Performance Analysis

Measured the difference between actual and promised delivery dates to evaluate delivery adherence.

| Metric | Result |
|---|---:|
| On-Time Orders | 593 |
| Late Orders | 47 |
| On-Time Delivery Rate | 92.66% |
| Average Delivery Deviation | -0.07 days |

A negative average delivery deviation indicates that deliveries occurred slightly ahead of schedule on average. Individual delays remain relevant because early deliveries can offset late deliveries in the average.

## KPI Methodology

### On-Time In-Full (OTIF)

OTIF = (Orders Delivered On Time and In Full / Total Orders) × 100

```excel
=--AND(G2<=F2,I2>=H2,H2>0)
```

### Fill Rate

Fill Rate = (Total Delivered Quantity / Total Ordered Quantity) × 100

```excel
=SUM(Table1[Delivered Qty])/SUM(Table1[Ordered Qty])
```

### On-Time Delivery

On-Time Delivery = (On-Time Orders / Total Orders) × 100

```excel
=COUNTIF(Table1[LT Variance],"<=0")/COUNTA(Table1[Order ID])
```

### In-Full Rate

In-Full Rate = (Fully Delivered Orders / Total Orders) × 100

```excel
=COUNTIF(Table1[Status],"Delivered")/COUNTA(Table1[Order ID])
```

### Forecast Accuracy

WAPE = Sum of Absolute Forecast Errors / Total Actual Demand

Forecast Accuracy = (1 − WAPE) × 100

```excel
=1-SUMPRODUCT(ABS(Demand_Forecast!C2:C49-Demand_Forecast!D2:D49))/SUM(Demand_Forecast!D2:D49)
```

### Delivery Deviation

Delivery Deviation = Actual Delivery Date − Promised Delivery Date

```excel
=G2-F2
```

| Value | Interpretation |
|---|---|
| Negative | Early Delivery |
| Zero | Delivered on Promised Date |
| Positive | Late Delivery |

### Quantity Shortfall

Quantity Shortfall = Total Ordered Quantity − Total Delivered Quantity

```excel
=SUM(Table1[Ordered Qty])-SUM(Table1[Delivered Qty])
```

## Business Insights & Recommendations

### Supplier Reliability

SUP002 recorded the lowest OTIF performance at 84.80%. A supplier performance review could investigate delivery delays and quantity discrepancies.

### Delivery Adherence

47 purchase orders were delivered after their promised delivery dates. Monitoring delayed orders and supplier lead-time consistency could support procurement planning.

### Quantity Fulfillment

Despite an overall fill rate of 99.46%, 28 purchase orders were partially fulfilled, resulting in a cumulative shortage of 3,908 units.

### Demand Planning

Forecast accuracy of 90.38% provides a baseline for evaluating demand planning performance. SKU-level forecast error monitoring could help identify opportunities for improvement.

### S&OP Decision Support

Supplier reliability, forecast accuracy and fulfillment metrics can support cross-functional discussions between procurement, demand planning and operations teams.

## Tools & Techniques

### Microsoft Excel

- Pivot Tables
- Excel Tables
- XLOOKUP
- SUMPRODUCT
- COUNTIF
- IF and AND Functions
- IFERROR
- Conditional Formatting
- Structured References
- KPI Reporting


## Workbook Structure

| Worksheet | Purpose |
|---|---|
| Orders | Purchase order transactions and calculated performance metrics |
| Products | Product master data, categories and unit costs |
| Suppliers | Supplier master data and standard lead times |
| Demand_Forecast | Monthly forecasted and actual demand |
| Summary | Consolidated supply chain KPIs |
| Supplier_Performance | Supplier-level OTIF benchmarking |
| Category_Performance | Product category fulfillment analysis |

## Dataset & Assumptions

This project uses simulated data developed for educational and portfolio purposes.

- Purchase orders were created between July and December 2024.
- Delivery records extend into January 2025 to accommodate supplier lead times.
- Delivery dates and fulfillment quantities were simulated using probability-based Excel formulas and subsequently fixed as values.
- OTIF requires 100% quantity fulfillment and delivery on or before the promised date.
- Forecast accuracy is calculated using 1 − WAPE.
- Supplier performance differences represent simulated outcomes.
- Forecast values are provided as analytical inputs.
- The project focuses on operational KPI analysis and S&OP decision support.

## Repository Structure

```text
Supply-Chain-Performance-S-OP-Analytics/
│
├── README.md
│
├── Excel/
│   └── SOP_Supply_Chain_Dataset.xlsx
│
└── Screenshots/
    ├── KPI_Summary.png
    ├── Purchase_Order_Data.png
    ├── Supplier_Performance.png
    └── Demand_Forecast.png
```



## Author

**Rishi Chandran**

B.Tech Industrial Engineering  
College of Engineering Trivandrum

[LinkedIn](https://www.linkedin.com/in/rishi-chandran-525970262/) | [GitHub](https://github.com/rishichandran1417)