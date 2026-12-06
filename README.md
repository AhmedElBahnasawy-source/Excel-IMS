# Excel-IMS [Automated Inventory Management System] 
Microsoft Excel | Problem Statement, Build Steps, and Submission Standard

# YOUR ROLE
Inventory and Operations Analyst	
# PRIMARY TOOL
Microsoft Excel
# SOURCE PACKAGE
Files supplied in the Automated-Inventory-Management-System-main project folder	
# FINAL HAND-IN
Working project file + documented evidence + concise insight summary

# Create an Excel-based inventory control solution that links master data, purchase and sales transactions, stock balances, reorder alerts, pivot analysis, and an executive dashboard.

# 1. Project Overview
Create an Excel-based inventory control solution that links master data, purchase and sales transactions, stock balances, reorder alerts, pivot analysis, and an executive dashboard.
# Your assignment
Build the project from the supplied source data and produce a dependable analytical result that a business user can navigate, validate, and use for decisions. The finished files already present in the folder may be inspected for context, but your submission must be reproducible and must not rely on broken local paths or hidden manual fixes.
# Business questions to answer
1.	What are the total purchase value, sales value, current stock value, and resulting profit/loss position?
2.	Which products and customers generate the highest sales activity?
3.	Which products are below the reorder threshold, and which supplier should be contacted?
4.	How do purchasing, sales, and remaining stock reconcile at product level?
5.	Can a user add new purchase or sales transactions without breaking formulas, pivots, or the dashboard?

# 2. Data Sources and Analysis Grain
# Asset | Role in the project |	Student action
* Customers_data.csv | Customer master: 10,000 records | Import as a structured Customers table; validate Customer_ID uniqueness and contact fields.
* products_data.csv |	Product and price master: 250 records | Import as Products; standardize Supplier_ID/Vendor_ID naming before lookup logic.
* suppliers_data.csv	| Supplier master: 250 product-supplier rows | Import as Vendors/Suppliers; distinguish the vendor key from product attributes.
* INVENTORY MANAGEMENT SYSTEM.xlsx | Reference workbook and final-state example | Rebuild or audit the model; do not depend on unexplained hard-coded values.
# Required grain and keys
# Entity / output |	Expected grain or key rule
* Customers |	One row per Customer_ID.
* Products |	One row per Product_ID with selling price, purchasing price, category, and supplier key.
* Suppliers	| One row per vendor-product assignment; Vendor_ID must be traceable.
* Purchases |	One row per purchase transaction line: product, vendor, date, units, cost, amount.
* Sales |	One row per sales transaction line: customer, product, date, quantity, price, amount.
* Inventory |	One calculated row per Product_ID.

# Data-control rule:
record counts, primary-key uniqueness, null handling, and totals must be documented before analysis. Never replace a missing value or remove a row without explaining the business meaning.

# 3. Required Build Steps
# Phase A — Prepare master data
1.	Load the three CSV files into separate structured Excel Tables named Customers, Products, and Vendors.
2.	Standardize IDs, remove stray spaces, confirm numeric price fields, and document duplicate contact details without deleting valid entities.
3.	Create a small data dictionary that explains every master-data key and price field.
# Phase B — Build transaction-entry tables
4.	Create Purchase_Data and Sales_Data tables with input columns visually separated from calculated columns.
5.	Use validated drop-downs for IDs and lookup formulas such as XLOOKUP or structured INDEX/MATCH to return product, customer, supplier, and price details.
6.	Calculate purchase amount and sales amount at line level; protect formula columns and test new-row expansion.
# Phase C — Build the inventory engine
7.	Create one inventory record per product and calculate purchased units, sold units, stock units, and stock value using SUMIFS or equivalent logic.
8.	Create a configurable reorder threshold and a notification field that identifies low-stock products and the relevant supplier contact.
9.	Add controls that flag negative stock, unknown IDs, blank transaction dates, zero/negative quantities, and selling price below purchasing price.
# Phase D — Analyze and automate
10.	Build PivotTables for KPIs, product performance, customer performance, and current stock by product/category.
11.	Connect PivotCharts and slicers where useful; use refreshable source ranges and confirm that new transactions flow into all pivots.
12.	Create clear navigation between Dashboard, New Entry, master-data, transaction, inventory, and analysis sheets.

# 4. Required Calculations and Analytical Logic
# Item |	Business definition |	Implementation / validation note
* Purchase amount |	Purchased units × purchasing cost	| Calculate per transaction and sum from Purchase_Data.
* Sales amount |	Sold quantity × selling price |	Calculate per transaction and sum from Sales_Data.
* Stock units |	Purchased units − sold units |	Must reconcile for every Product_ID; flag values below zero.
* Stock value |	Stock units × purchasing cost |	Use a documented valuation basis and consistent product cost.
* Profit / loss position |	Sales value + ending stock value − purchase value |	Label this as an inventory-position result, not realized accounting profit, unless cost-of-goods logic is added.
* Reorder alert |	Stock units below the chosen threshold |	Return product, vendor, and phone/contact detail.

# Use clear, business-facing names. Keep calculation logic separate from presentation formatting, and reconcile every major total to the underlying source before creating conclusions.

# 5. Required Final Experience
# Output / page |	Minimum content and interaction
* Dashboard |	KPI cards for customers, products, purchases, sales, stock value, and profit/loss; Top 10 Products; Top 10 Customers; product stock chart; reorder notification panel.
* New Entry |	Clearly labeled links/buttons to purchase and sales entry areas with short user instructions.
* Purchase and Sales |	Expandable structured transaction tables with validation, automated lookups, and line calculations.
* Inventory |	Product-level balances, stock values, and reorder notifications.
* Pivot Analysis	| Visible PivotTables used by the dashboard, named clearly and refreshable.

# Presentation standard
•	Use a consistent visual hierarchy, readable titles, meaningful labels, and appropriate number/date/currency formats.
•	Avoid decorative visuals that do not answer a business question. Every chart must have a clear analytical purpose.
•	Provide filters or parameters only where they improve exploration, and confirm that all dependent visuals respond correctly.
•	State at least three evidence-based findings and two practical recommendations. Do not confuse correlation with causation.

# 6. Validation and Quality Checklist
•	Reconcile total purchased units and sold units from transactions to product-level inventory summaries.
•	Test at least one new purchase and one new sale, then refresh all pivots and confirm the dashboard changes.
•	Confirm that the Supplier_ID/Vendor_ID naming mismatch is resolved consistently across tables and formulas.
•	Check that product and customer rankings use sales activity, not current inventory value.
•	Refresh or rerun the complete solution from the original source files with no missing-path errors.
•	Check that totals remain consistent across tables, calculations, pivots/measures, and final visuals.
•	Check labels, sorting, filters, null categories, and date boundaries; remove accidental blank or total rows.
•	Document assumptions, exceptions, and any change made to the source interpretation.
•	Remove temporary cells, unused visuals, debugging output, and hard-coded local paths before submission.

# 7. Submission Package
•	The editable working file in its native format, with all data connections and formulas/code preserved.
•	A final exported PDF or image set of the completed report/dashboard/notebook output.
•	A one-page insight note containing the business questions, key findings, recommendations, and documented assumptions.

# Assessment focus
# Area	| What good work demonstrates
* Data preparation |	Traceable cleaning, correct types, explicit exceptions, and reproducible refresh.
* Analytical correctness |	Right grain, joins/relationships, formulas, calculations, and reconciled totals.
* Business usefulness |	Questions answered clearly, useful segmentation, and conclusions supported by evidence.
* Communication |	Logical flow, legible design, concise annotations, and professional naming.
* Technical quality |	Organized solution, no broken references, and no avoidable manual steps.

# Appendix A. Formula and Function Guide
These formulas match the table names and field names in INVENTORY MANAGEMENT SYSTEM.xlsx. Enter each formula in the first data row of the stated Excel Table; the structured reference will fill down automatically. Create a named cell called Reorder_Level and enter 5 in that cell.
# Entry convention. 
Excel formulas use comma separators; replace commas with semicolons only if the local Excel installation requires them. Power BI measures are created through Modeling > New measure; calculated columns through Modeling > New column; calculated tables through Modeling > New table.

# A1. Purchase and sales transaction formulas
Excel Table formulas
# Output / field |	Function(s)	| Copy-ready formula / DAX
* Purchase_Data [Product_Name]	| IFERROR + VLOOKUP | =IFERROR(VLOOKUP([@Product_ID],Products[#All],2,FALSE),"")
* Purchase_Data [Vendor_ID]	| IFERROR + VLOOKUP	| =IFERROR(VLOOKUP([@Product_ID],Vendors[#All],2,FALSE),"")
* Purchase_Data [Vendor_Name] |	IFERROR + VLOOKUP |	=IFERROR(VLOOKUP([@Product_ID],Vendors[#All],3,FALSE),"")
* Purchase_Data [Cost]	| IFERROR + VLOOKUP |	=IFERROR(VLOOKUP([@Product_ID],Products[#All],6,FALSE),0)
* Purchase_Data [Amount]	IFERROR + multiplication |	=IFERROR([@Units]*[@Cost],0)
* Sales_Data [Cust_Full_Name]	| IFERROR + VLOOKUP	| =IFERROR(VLOOKUP([@Customer_ID],Customers[#All],2,FALSE),"")
* Sales_Data [Product_Name]	| IFERROR + VLOOKUP	| =IFERROR(VLOOKUP([@Product_ID],Products[#All],2,FALSE),"")
* Sales_Data [Stocks(Unit)]	| IFERROR + VLOOKUP	| =IFERROR(VLOOKUP([@Product_ID],Inventory_Data[#All],6,FALSE),0)
* Sales_Data [Price]	| IFERROR + VLOOKUP	| =IFERROR(VLOOKUP([@Product_ID],Products[#All],5,FALSE),0)
* Sales_Data [Total_Amount]	| IFERROR + multiplication	| =IFERROR([@Price]*[@Quantity],0)

# A2. Inventory engine formulas
Excel Table formulas
# Output / field	| Function(s)	| Copy-ready formula / DAX
* Inventory_Data [Product_ID]	| IFERROR + structured reference	| =IFERROR(Products[[#This Row],[Product_ID]],"")
* Inventory_Data [Product_Name]	| IFERROR + structured reference |	=IFERROR(Products[[#This Row],[Product_Name]],"")
* Inventory_Data [Cost] |	IFERROR + VLOOKUP |	=IFERROR(VLOOKUP([@Product_ID],Products[#All],6,FALSE),0)
* Inventory_Data [P_Units]	| IFERROR + SUMIF	| =IFERROR(SUMIF(Purchase_Data[Product_Name],[@Product_Name],Purchase_Data[Units]),0)
* Inventory_Data [S_Units] |	IFERROR + SUMIF	| =IFERROR(SUMIF(Sales_Data[Product_Name],[@Product_Name],Sales_Data[Quantity]),0)
* Inventory_Data [Stock]	| IFERROR + subtraction |	=IFERROR([@P_Units]-[@S_Units],0)
* Inventory_Data [Stock_Amount]	| IFERROR + multiplication	| =IFERROR([@Cost]*[@Stock],0)
* Inventory_Data [Notifications]	| IF + IFERROR + VLOOKUP |	=IFERROR(IF([@Stock]<Reorder_Level,"REORDER|"&[@Product_Name]&"|Phone:"&VLOOKUP([@Product_ID],Vendors[#All],5,FALSE),"OK"),"")

# A3. Dashboard KPI formulas
Excel worksheet formulas
# Output / field |	Function(s) |	Copy-ready formula / DAX
* Total Customers |	GETPIVOTDATA |	=GETPIVOTDATA("Cust_Full_Name",'Pivot Tables'!$A$2)
* Total Products |	GETPIVOTDATA |	=GETPIVOTDATA("Product_Name",'Pivot Tables'!$A$5)
* Total Purchase Value |	GETPIVOTDATA |	=GETPIVOTDATA("Amount",'Pivot Tables'!$A$8)
* Total Sales Value	| GETPIVOTDATA |	=GETPIVOTDATA("Total_Amount",'Pivot Tables'!$A$11)
* Current Stock Value	| GETPIVOTDATA |	=GETPIVOTDATA("Stock_Amount",'Pivot Tables'!$A$26)
* Net Inventory Position	| Addition - subtraction	| ='Pivot Tables'!C12+'Pivot Tables'!C27-'Pivot Tables'!C9

# A4. Required validation before dashboard build
•	Compare total purchased units by Product_ID with Inventory_Data[P_Units].
•	Compare total sold units by Product_ID with Inventory_Data[S_Units].
•	Confirm that Stock = P_Units - S_Units and that no sale exceeds the available stock.
•	If GETPIVOTDATA returns #REF!, regenerate the formula by typing = and clicking the required PivotTable value because the PivotTable anchor moved.

# A5. Student implementation sequence
1.	Standardize the table and column names exactly as stated in this appendix.
2.	Create and validate row-level Excel formulas or DAX calculated columns first.
3.	Create the measures, set number formats, and test them in a simple table visual or PivotTable.
4.	Reconcile totals to the source data before building KPI cards and charts.
5.	Build the dashboard only after all validation checks pass.
