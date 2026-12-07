# Supply Chain Performance & S&OP Analytics

An end-to-end supply chain analytics project developed using Microsoft Excel to evaluate supplier performance, monitor demand forecast accuracy, analyze procurement operations, and support data-driven Sales & Operations Planning (S&OP) decisions.

## Project Overview

This project analyzes supplier reliability, purchase order fulfillment, demand planning effectiveness, and lead time variability across a simulated supply chain network.

| Parameter | Details |
|---|---|
| Suppliers | 5 |
| SKUs | 8 |
| Regions | 4 |
| Purchase Orders | 640 |
| Analysis Period | July – December 2024 |
| Primary Tool | Microsoft Excel |
| Project Domain | Supply Chain Analytics & S&OP |

## Key Performance Indicators

| KPI | Result |
|---|---:|
| Overall OTIF | 30.63% |
| Fill Rate | 93.63% |
| Forecast Accuracy | 90.91% |
| Average Lead Time Variance | +0.51 Days |
| Purchase Orders Analyzed | 640 |

## Project Modules

### 1. Supplier Performance Analysis

Evaluated five suppliers using key procurement and service-level performance indicators.

- Analyzed On-Time In-Full (OTIF) performance.
- Benchmarked supplier delivery reliability.
- Evaluated order fulfillment and delivery commitment adherence.
- Identified underperforming suppliers requiring corrective action.

**Key Finding:** SUP005 recorded the lowest OTIF performance at 27.41%, highlighting a significant supplier reliability concern.

### 2. Demand Forecast Performance

Analyzed forecasted demand against actual demand across eight SKUs over six months.

- Measured forecast accuracy across the product portfolio.
- Compared forecasted and actual demand.
- Evaluated demand planning effectiveness.
- Identified opportunities to improve forecasting performance.

**Key Finding:** Overall forecast accuracy reached 90.91%.

### 3. Inventory & Order Fulfillment Analytics

Evaluated order fulfillment performance across 640 purchase orders.

- Calculated order-level Fill Rate.
- Analyzed ordered versus delivered quantities.
- Evaluated fulfillment performance across product categories.
- Identified potential service-level risks.

**Key Finding:** The supply chain achieved an overall Fill Rate of 93.63%.

### 4. Lead Time Variance Analysis

Assessed supplier delivery consistency by comparing promised delivery dates with actual delivery dates.

- Calculated supplier lead time variance.
- Identified early and delayed deliveries.
- Evaluated delivery variability.
- Assessed the implications for procurement and inventory planning.

**Key Finding:** Average lead time variance was +0.51 days.

## Key Business Insights

**1. Supplier Reliability Needs Improvement**

Overall OTIF performance was 30.63%, indicating significant gaps in supplier delivery consistency.

**2. SUP005 Is a Supplier Risk**

SUP005 recorded the lowest OTIF at 27.41% and should be prioritized for supplier performance improvement initiatives.

**3. Forecast Accuracy Is Relatively Strong**

Forecast accuracy reached 90.91%, providing a useful foundation for demand planning and S&OP activities.

**4. Order Fulfillment Performance Is Stronger Than OTIF**

The network maintained a 93.63% Fill Rate despite considerably lower OTIF performance, highlighting the difference between quantity fulfillment and complete, on-time delivery.

**5. Lead Time Variability Affects Planning Stability**

The average lead time variance of +0.51 days indicates a small average delay, although supplier-level variations require further investigation.

## Tools & Techniques

**Microsoft Excel**
- Pivot Tables
- VLOOKUP
- COUNTIFS
- SUMPRODUCT
- Conditional Formatting
- KPI Calculations
- Data Analysis
- Dashboard Development

**Supply Chain Concepts**
- Sales & Operations Planning (S&OP)
- Supplier Performance Management
- On-Time In-Full (OTIF)
- Fill Rate Analysis
- Demand Forecast Accuracy
- Procurement Analytics
- Lead Time Variance
- Service-Level Monitoring

## Dataset Structure

The Excel workbook contains the following worksheets:

| Worksheet | Description |
|---|---|
| Orders | Purchase order and supplier delivery records |
| Demand_Forecast | Forecasted versus actual demand |
| Products | SKU and product category information |
| Suppliers | Supplier master data and standard lead times |
| Summary | Consolidated supply chain KPIs |
| pivot-orders | Supplier-level OTIF analysis |
| Sheet6 | Product category fulfillment analysis |

## Business Value

This project demonstrates how operational and procurement data can be transformed into actionable supply chain insights.

Key applications include:

- Improving supplier performance visibility.
- Identifying procurement and delivery inefficiencies.
- Monitoring demand planning effectiveness.
- Evaluating order fulfillment and service levels.
- Supporting S&OP discussions through KPI-based reporting.
- Prioritizing supplier improvement initiatives.

## Project Files

- `SOP_Supply_Chain_Dataset.xlsx` – Dataset, analysis and KPI calculations.

## Project Tags

`Supply Chain Analytics` `Sales & Operations Planning` `S&OP` `Supplier Performance` `Procurement Analytics` `OTIF` `Fill Rate` `Demand Forecasting` `Inventory Analytics` `Microsoft Excel`
