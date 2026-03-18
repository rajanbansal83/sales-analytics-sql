/*
================================================================================
  SALES ANALYTICS PROJECT — COMPLETE RUNNABLE SQL SCRIPT
  Tool    : SQL Server Management Studio (SSMS)
  Database: SalesAnalytics
  Author  : Data Analyst Team
  Version : 1.0
--------------------------------------------------------------------------------
  ASSUMPTION : Tables Customer, [Order], Shipping already exist in dbo schema
               with data imported from the three CSV files.

  HOW TO RUN :
    1. Open this file in SSMS (File > Open > File)
    2. Connect to your SQL Server instance
    3. Select all (Ctrl+A) and Execute (F5)
       — OR run each section individually using the section headers as guides

  WHAT THIS FILE DOES (in order):
    SECTION 0  : Use / create the database
    SECTION 1  : Data quality validation checks
    SECTION 2  : Create dw schema + warehouse tables (DDL)
    SECTION 3  : Load dimension tables
    SECTION 4  : Load fact table
    SECTION 5  : Stored procedures for each business requirement
    SECTION 6  : Execute all stored procedures (runs reports, saves results)
    SECTION 7  : QA stored procedure (12 automated test cases)
    SECTION 8  : Bonus KPI stored procedures
    SECTION 9  : Master stored procedure — runs the full pipeline in one call

  OUTPUT TABLES CREATED (alias names for reporting):
    dw.DIM_CUSTOMER                  — Customer dimension
    dw.DIM_PRODUCT                   — Product dimension
    dw.FACT_ORDER_SHIPPING           — Central fact table
    dw.RPT_Pending_By_Country        — Req 1 result
    dw.RPT_Customer_Product_Summary  — Req 2 result
    dw.RPT_Max_Product_By_Country    — Req 3 result
    dw.RPT_Top_Product_By_Age_Group  — Req 4 result
    dw.RPT_Min_Country_Sales         — Req 5 result
    dw.RPT_QA_Results                — QA test results
    dw.RPT_Product_Revenue           — Bonus: product leaderboard
    dw.RPT_Country_Dashboard         — Bonus: country performance
    dw.RPT_Age_Group_Spend           — Bonus: age group analysis
================================================================================
*/


/*
================================================================================
  SECTION 0 — DATABASE SETUP
================================================================================
*/

-- Switch to or create the SalesAnalytics database
IF NOT EXISTS (SELECT name FROM sys.databases WHERE name = 'SalesAnalytics')
BEGIN
    CREATE DATABASE SalesAnalytics;
    PRINT 'Database SalesAnalytics created.';
END
ELSE
    PRINT 'Database SalesAnalytics already exists — switching context.';
GO

USE SalesAnalytics;
GO

-- Create the data warehouse schema (dw) to keep things separate from raw tables
IF NOT EXISTS (SELECT * FROM sys.schemas WHERE name = 'dw')
BEGIN
    EXEC('CREATE SCHEMA dw');
    PRINT 'Schema dw created.';
END
ELSE
    PRINT 'Schema dw already exists.';
GO

PRINT '====== SECTION 0 COMPLETE: Database and schema ready ======';
GO


/*
================================================================================
  SECTION 1 — DATA QUALITY VALIDATION CHECKS
  Run these first to confirm source data is clean before building the warehouse.
  All checks print PASS/FAIL — review Messages tab in SSMS.
================================================================================
*/

-- ── 1.1 Row counts ─────────────────────────────────────────────────────────
PRINT '--- 1.1 Row Counts ---';
SELECT 'Customer'  AS Source_Table, COUNT(*) AS Row_Count FROM Customer
UNION ALL
SELECT '[Order]',                   COUNT(*)              FROM [Order]
UNION ALL
SELECT 'Shipping',                  COUNT(*)              FROM Shipping;
-- Expected: 250 / 250 / 250


-- ── 1.2 NULL checks ────────────────────────────────────────────────────────
PRINT '--- 1.2 NULL Checks ---';

SELECT 'Customer NULLs' AS Table_Check,
    SUM(CASE WHEN Customer_ID IS NULL THEN 1 ELSE 0 END) AS Null_Customer_ID,
    SUM(CASE WHEN First       IS NULL THEN 1 ELSE 0 END) AS Null_First,
    SUM(CASE WHEN Last        IS NULL THEN 1 ELSE 0 END) AS Null_Last,
    SUM(CASE WHEN Age         IS NULL THEN 1 ELSE 0 END) AS Null_Age,
    SUM(CASE WHEN Country     IS NULL THEN 1 ELSE 0 END) AS Null_Country
FROM Customer;
-- Expected: all 0

SELECT 'Order NULLs' AS Table_Check,
    SUM(CASE WHEN Order_ID    IS NULL THEN 1 ELSE 0 END) AS Null_Order_ID,
    SUM(CASE WHEN Item        IS NULL THEN 1 ELSE 0 END) AS Null_Item,
    SUM(CASE WHEN Amount      IS NULL THEN 1 ELSE 0 END) AS Null_Amount,
    SUM(CASE WHEN Customer_ID IS NULL THEN 1 ELSE 0 END) AS Null_Customer_ID
FROM [Order];
-- Expected: all 0

SELECT 'Shipping NULLs' AS Table_Check,
    SUM(CASE WHEN Shipping_ID IS NULL THEN 1 ELSE 0 END) AS Null_Shipping_ID,
    SUM(CASE WHEN Status      IS NULL THEN 1 ELSE 0 END) AS Null_Status,
    SUM(CASE WHEN Customer_ID IS NULL THEN 1 ELSE 0 END) AS Null_Customer_ID
FROM Shipping;
-- Expected: all 0


-- ── 1.3 Duplicate primary key checks ───────────────────────────────────────
PRINT '--- 1.3 Duplicate PK Checks (expect 0 rows each) ---';

SELECT 'Duplicate Customer_ID' AS Check_Name, Customer_ID, COUNT(*) AS Cnt
FROM Customer GROUP BY Customer_ID HAVING COUNT(*) > 1;

SELECT 'Duplicate Order_ID' AS Check_Name, Order_ID, COUNT(*) AS Cnt
FROM [Order] GROUP BY Order_ID HAVING COUNT(*) > 1;

SELECT 'Duplicate Shipping_ID' AS Check_Name, Shipping_ID, COUNT(*) AS Cnt
FROM Shipping GROUP BY Shipping_ID HAVING COUNT(*) > 1;


-- ── 1.4 Referential integrity ──────────────────────────────────────────────
PRINT '--- 1.4 Referential Integrity ---';

-- Order Customer_IDs not in Customer (expect 0 rows)
SELECT 'Order -> Customer orphan' AS Check_Name, o.Customer_ID
FROM [Order] o
WHERE NOT EXISTS (SELECT 1 FROM Customer c WHERE c.Customer_ID = o.Customer_ID);

-- Shipping Customer_IDs not in Customer (expect 0 rows)
SELECT 'Shipping -> Customer orphan' AS Check_Name, s.Customer_ID
FROM Shipping s
WHERE NOT EXISTS (SELECT 1 FROM Customer c WHERE c.Customer_ID = s.Customer_ID);


-- ── 1.5 Structural gap analysis (key data quality findings) ────────────────
PRINT '--- 1.5 Structural Gaps ---';

-- Customers with Orders but NO Shipping record (found: 61)
SELECT 'Customers: Order but no Shipping' AS Gap_Type, COUNT(DISTINCT o.Customer_ID) AS Count
FROM [Order] o
WHERE NOT EXISTS (SELECT 1 FROM Shipping s WHERE s.Customer_ID = o.Customer_ID);

-- Customers with Shipping but NO Order (found: 55)
SELECT 'Customers: Shipping but no Order' AS Gap_Type, COUNT(DISTINCT s.Customer_ID) AS Count
FROM Shipping s
WHERE NOT EXISTS (SELECT 1 FROM [Order] o WHERE o.Customer_ID = s.Customer_ID);

-- Customers with MIXED shipping statuses — causes ambiguity (found: 37)
-- NOTE: This is why joining Order + Shipping on Customer_ID is unreliable.
-- One customer can have both Pending and Delivered rows in Shipping,
-- creating a Cartesian product when joined with multiple orders.
SELECT 'Customers with mixed Shipping Status' AS Gap_Type, COUNT(*) AS Count
FROM (
    SELECT Customer_ID
    FROM Shipping
    GROUP BY Customer_ID
    HAVING COUNT(DISTINCT Status) > 1
) x;

-- Confirm: No direct Order-Shipping FK exists
-- Ship_ID column does NOT exist in [Order]   — join will fan-out
-- Order_ID column does NOT exist in Shipping — cannot trace order per shipment
-- ⚠ This is the most critical structural gap in the source data

PRINT '====== SECTION 1 COMPLETE: Data Quality Checks done ======';
GO


/*
================================================================================
  SECTION 2 — CREATE DATA WAREHOUSE TABLES (DDL)
  Safe to re-run — uses DROP IF EXISTS before each CREATE.
================================================================================
*/

-- ── 2.1 DIM_CUSTOMER ──────────────────────────────────────────────────────
DROP TABLE IF EXISTS dw.DIM_CUSTOMER;
GO

CREATE TABLE dw.DIM_CUSTOMER (
    Customer_SK   INT IDENTITY(1,1) NOT NULL,   -- Surrogate key (warehouse-generated)
    Customer_ID   INT               NOT NULL,   -- Business / natural key from source
    First_Name    NVARCHAR(100)     NOT NULL,
    Last_Name     NVARCHAR(100)     NOT NULL,
    Full_Name     NVARCHAR(200)     NOT NULL,   -- Derived: CONCAT(First,' ',Last)
    Age           INT               NOT NULL,
    Age_Group     NVARCHAR(20)      NOT NULL,   -- Derived: 'Under 30' / '30 and Above'
    Country       NVARCHAR(100)     NOT NULL,
    Created_Dt    DATE              NOT NULL    DEFAULT CAST(GETDATE() AS DATE),
    CONSTRAINT PK_DIM_CUSTOMER    PRIMARY KEY (Customer_SK),
    CONSTRAINT UQ_DIM_CUSTOMER_ID UNIQUE      (Customer_ID)
);
GO
PRINT 'dw.DIM_CUSTOMER created.';


-- ── 2.2 DIM_PRODUCT ───────────────────────────────────────────────────────
DROP TABLE IF EXISTS dw.DIM_PRODUCT;
GO

CREATE TABLE dw.DIM_PRODUCT (
    Product_SK       INT IDENTITY(1,1) NOT NULL,  -- Surrogate key
    Product_Name     NVARCHAR(200)     NOT NULL,  -- Item name from [Order]
    Product_Category NVARCHAR(100)     NULL,      -- MISSING in source; placeholder for future enrichment
    Standard_Price   DECIMAL(10,2)     NOT NULL,  -- Derived as AVG(Amount) per product
    Created_Dt       DATE              NOT NULL   DEFAULT CAST(GETDATE() AS DATE),
    CONSTRAINT PK_DIM_PRODUCT    PRIMARY KEY (Product_SK),
    CONSTRAINT UQ_DIM_PRODUCT_NM UNIQUE      (Product_Name)
);
GO
PRINT 'dw.DIM_PRODUCT created.';


-- ── 2.3 FACT_ORDER_SHIPPING ───────────────────────────────────────────────
DROP TABLE IF EXISTS dw.FACT_ORDER_SHIPPING;
GO

CREATE TABLE dw.FACT_ORDER_SHIPPING (
    Order_SK         INT IDENTITY(1,1) NOT NULL,  -- Surrogate PK
    Order_ID         INT               NOT NULL,  -- Business key from [Order]
    Customer_SK      INT               NOT NULL,  -- FK -> DIM_CUSTOMER
    Customer_ID      INT               NOT NULL,  -- Natural key retained for traceability
    Product_SK       INT               NOT NULL,  -- FK -> DIM_PRODUCT
    Item             NVARCHAR(200)     NOT NULL,  -- Denormalised product name
    Amount           DECIMAL(10,2)     NOT NULL,  -- Order value
    Quantity         INT               NULL,      -- *** MISSING IN SOURCE *** placeholder
    Shipping_Status  NVARCHAR(50)      NULL,      -- Pending / Delivered (Customer-level bridge)
    Shipping_ID      INT               NULL,      -- Retained for traceability
    Order_Dt         DATE              NULL,      -- *** MISSING IN SOURCE *** placeholder
    Ship_Dt          DATE              NULL,      -- *** MISSING IN SOURCE *** placeholder
    Country          NVARCHAR(100)     NOT NULL,  -- Denormalised from DIM_CUSTOMER
    Age_Group        NVARCHAR(20)      NOT NULL,  -- Denormalised from DIM_CUSTOMER
    ETL_Load_Dt      DATE              NOT NULL   DEFAULT CAST(GETDATE() AS DATE),
    CONSTRAINT PK_FACT              PRIMARY KEY  (Order_SK),
    CONSTRAINT UQ_FACT_ORDER_ID     UNIQUE       (Order_ID),
    CONSTRAINT FK_FACT_CUSTOMER     FOREIGN KEY  (Customer_SK) REFERENCES dw.DIM_CUSTOMER(Customer_SK),
    CONSTRAINT FK_FACT_PRODUCT      FOREIGN KEY  (Product_SK)  REFERENCES dw.DIM_PRODUCT(Product_SK),
    CONSTRAINT CK_FACT_AMOUNT       CHECK        (Amount > 0),
    CONSTRAINT CK_FACT_SHIP_STATUS  CHECK        (Shipping_Status IN ('Pending','Delivered') OR Shipping_Status IS NULL)
);
GO
PRINT 'dw.FACT_ORDER_SHIPPING created.';


-- ── 2.4 Output / Report tables (alias result tables for stored procedures) ─
-- These tables persist the SP results so they can be queried any time.
-- Naming convention: dw.RPT_<ReportName>

DROP TABLE IF EXISTS dw.RPT_Pending_By_Country;
CREATE TABLE dw.RPT_Pending_By_Country (
    Country                 NVARCHAR(100)  NOT NULL,
    Shipping_Status         NVARCHAR(50)   NOT NULL,
    Total_Orders            INT            NOT NULL,
    Total_Amount_Pending    DECIMAL(12,2)  NOT NULL,
    Report_Run_Dt           DATETIME       NOT NULL DEFAULT GETDATE()
);
GO

DROP TABLE IF EXISTS dw.RPT_Customer_Product_Summary;
CREATE TABLE dw.RPT_Customer_Product_Summary (
    Customer_ID             INT            NOT NULL,
    Full_Name               NVARCHAR(200)  NOT NULL,
    Country                 NVARCHAR(100)  NOT NULL,
    Age                     INT            NOT NULL,
    Age_Group               NVARCHAR(20)   NOT NULL,
    Product                 NVARCHAR(200)  NOT NULL,
    Total_Transactions      INT            NOT NULL,
    Total_Quantity          INT            NULL,     -- NULL until Quantity sourced
    Total_Amount_Spent      DECIMAL(12,2)  NOT NULL,
    Avg_Order_Value         DECIMAL(12,2)  NOT NULL,
    Report_Run_Dt           DATETIME       NOT NULL DEFAULT GETDATE()
);
GO

DROP TABLE IF EXISTS dw.RPT_Max_Product_By_Country;
CREATE TABLE dw.RPT_Max_Product_By_Country (
    Country                 NVARCHAR(100)  NOT NULL,
    Max_Purchased_Product   NVARCHAR(200)  NOT NULL,
    Total_Orders            INT            NOT NULL,
    Report_Run_Dt           DATETIME       NOT NULL DEFAULT GETDATE()
);
GO

DROP TABLE IF EXISTS dw.RPT_Top_Product_By_Age_Group;
CREATE TABLE dw.RPT_Top_Product_By_Age_Group (
    Age_Group               NVARCHAR(20)   NOT NULL,
    Most_Purchased_Product  NVARCHAR(200)  NOT NULL,
    Total_Orders            INT            NOT NULL,
    Report_Run_Dt           DATETIME       NOT NULL DEFAULT GETDATE()
);
GO

DROP TABLE IF EXISTS dw.RPT_Min_Country_Sales;
CREATE TABLE dw.RPT_Min_Country_Sales (
    Rank_Position           INT            NOT NULL,
    Country                 NVARCHAR(100)  NOT NULL,
    Total_Transactions      INT            NOT NULL,
    Total_Sales_Amount      DECIMAL(12,2)  NOT NULL,
    Avg_Order_Value         DECIMAL(12,2)  NOT NULL,
    Report_Run_Dt           DATETIME       NOT NULL DEFAULT GETDATE()
);
GO

DROP TABLE IF EXISTS dw.RPT_QA_Results;
CREATE TABLE dw.RPT_QA_Results (
    Test_ID                 INT            NOT NULL,
    Test_Name               NVARCHAR(200)  NOT NULL,
    Expected_Result         NVARCHAR(50)   NOT NULL,
    Actual_Result           NVARCHAR(50)   NOT NULL,
    Status                  NVARCHAR(10)   NOT NULL,  -- PASS / FAIL
    Run_Dt                  DATETIME       NOT NULL DEFAULT GETDATE()
);
GO

DROP TABLE IF EXISTS dw.RPT_Product_Revenue;
CREATE TABLE dw.RPT_Product_Revenue (
    Revenue_Rank            INT            NOT NULL,
    Product_Name            NVARCHAR(200)  NOT NULL,
    Total_Orders            INT            NOT NULL,
    Total_Revenue           DECIMAL(12,2)  NOT NULL,
    Avg_Order_Value         DECIMAL(12,2)  NOT NULL,
    Report_Run_Dt           DATETIME       NOT NULL DEFAULT GETDATE()
);
GO

DROP TABLE IF EXISTS dw.RPT_Country_Dashboard;
CREATE TABLE dw.RPT_Country_Dashboard (
    Country                 NVARCHAR(100)  NOT NULL,
    Total_Orders            INT            NOT NULL,
    Unique_Customers        INT            NOT NULL,
    Total_Revenue           DECIMAL(12,2)  NOT NULL,
    Avg_Order_Value         DECIMAL(12,2)  NOT NULL,
    Pending_Count           INT            NOT NULL,
    Delivered_Count         INT            NOT NULL,
    Pending_Pct             DECIMAL(5,2)   NOT NULL,
    Report_Run_Dt           DATETIME       NOT NULL DEFAULT GETDATE()
);
GO

DROP TABLE IF EXISTS dw.RPT_Age_Group_Spend;
CREATE TABLE dw.RPT_Age_Group_Spend (
    Age_Group               NVARCHAR(20)   NOT NULL,
    Unique_Customers        INT            NOT NULL,
    Total_Orders            INT            NOT NULL,
    Total_Revenue           DECIMAL(12,2)  NOT NULL,
    Avg_Spend_Per_Order     DECIMAL(12,2)  NOT NULL,
    Report_Run_Dt           DATETIME       NOT NULL DEFAULT GETDATE()
);
GO

PRINT '====== SECTION 2 COMPLETE: All tables created ======';
GO


/*
================================================================================
  SECTION 3 — LOAD DIMENSION TABLES
================================================================================
*/

-- ── 3.1 Load DIM_CUSTOMER ─────────────────────────────────────────────────
-- Derives Full_Name (CONCAT) and Age_Group (CASE) during load
INSERT INTO dw.DIM_CUSTOMER
    (Customer_ID, First_Name, Last_Name, Full_Name, Age, Age_Group, Country)
SELECT
    Customer_ID,
    First                                   AS First_Name,
    Last                                    AS Last_Name,
    CONCAT(First, ' ', Last)                AS Full_Name,
    Age,
    CASE
        WHEN Age < 30 THEN 'Under 30'
        ELSE '30 and Above'
    END                                     AS Age_Group,
    Country
FROM Customer;
GO

--PRINT 'DIM_CUSTOMER loaded: ' + CAST((SELECT COUNT(*) FROM dw.DIM_CUSTOMER) AS VARCHAR) + ' rows.';
-- Expected: 250


-- ── 3.2 Load DIM_PRODUCT ──────────────────────────────────────────────────
-- Extracts 8 distinct products from [Order]; uses AVG(Amount) as proxy price
INSERT INTO dw.DIM_PRODUCT (Product_Name, Standard_Price)
SELECT
    Item                AS Product_Name,
    AVG(Amount)         AS Standard_Price
FROM [Order]
GROUP BY Item;
GO


--PRINT 'DIM_PRODUCT loaded: ' + CAST((SELECT COUNT(*) FROM dw.DIM_PRODUCT) AS VARCHAR) + ' rows.';
-- Expected: 8

PRINT '====== SECTION 3 COMPLETE: Dimensions loaded ======';
GO


/*
================================================================================
  SECTION 4 — LOAD FACT TABLE
  NOTE ON SHIPPING JOIN WORKAROUND:
  [Order] and Shipping share NO direct FK. The only bridge is Customer_ID.
  For customers with multiple shipments and mixed statuses (37 customers),
  we apply a priority rule: if ANY shipment is Pending -> classify as Pending.
  This is a documented limitation. Accuracy improves once Ship_ID FK is added
  to the [Order] table in the source system.
================================================================================
*/

;WITH
-- Step A: For each customer, resolve ONE status using Pending > Delivered priority
ShipPriority AS (
    SELECT
        Customer_ID,
        MIN(Shipping_ID)                                         AS Shipping_ID,
        MAX(CASE WHEN Status = 'Pending' THEN 1 ELSE 0 END)     AS Has_Pending
    FROM Shipping
    GROUP BY Customer_ID
),
ShipResolved AS (
    SELECT
        Customer_ID,
        Shipping_ID,
        CASE WHEN Has_Pending = 1 THEN 'Pending'
             ELSE 'Delivered'
        END AS Shipping_Status
    FROM ShipPriority
)

-- Step B: Insert all orders, joining to both dimensions and resolved shipping
INSERT INTO dw.FACT_ORDER_SHIPPING
    (Order_ID, Customer_SK, Customer_ID, Product_SK, Item,
     Amount, Quantity, Shipping_Status, Shipping_ID,
     Order_Dt, Ship_Dt, Country, Age_Group)
SELECT
    o.Order_ID,
    dc.Customer_SK,
    o.Customer_ID,
    dp.Product_SK,
    o.Item,
    o.Amount,
    NULL                    AS Quantity,        -- Missing in source; placeholder
    sr.Shipping_Status,
    sr.Shipping_ID,
    NULL                    AS Order_Dt,        -- Missing in source; placeholder
    NULL                    AS Ship_Dt,         -- Missing in source; placeholder
    dc.Country,
    dc.Age_Group
FROM [Order]                    o
INNER JOIN dw.DIM_CUSTOMER      dc  ON  o.Customer_ID  = dc.Customer_ID
INNER JOIN dw.DIM_PRODUCT       dp  ON  o.Item         = dp.Product_Name
LEFT  JOIN ShipResolved         sr  ON  o.Customer_ID  = sr.Customer_ID;
GO

--PRINT 'FACT_ORDER_SHIPPING loaded: ' + CAST((SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING) AS VARCHAR) + ' rows.';
-- Expected: 250

PRINT '====== SECTION 4 COMPLETE: Fact table loaded ======';
GO


/*
================================================================================
  SECTION 5 — STORED PROCEDURES FOR EACH BUSINESS REQUIREMENT
  Each SP:
    1. Truncates its output table
    2. Runs the business query
    3. Inserts results into the corresponding dw.RPT_ alias table
    4. Selects from the output table so results show in SSMS Results tab
================================================================================
*/

-- ── SP 1: Pending Amount by Country (Requirement 1) ───────────────────────
CREATE OR ALTER PROCEDURE dw.USP_RPT_Pending_By_Country
AS
BEGIN
    SET NOCOUNT ON;

    -- Clear previous run
    TRUNCATE TABLE dw.RPT_Pending_By_Country;

    -- Insert fresh results
    -- DOCUMENTED ASSUMPTION: Shipping_Status is resolved at Customer level.
    -- Customers with both Pending and Delivered shipments are classified Pending.
    INSERT INTO dw.RPT_Pending_By_Country
        (Country, Shipping_Status, Total_Orders, Total_Amount_Pending)
    SELECT
        f.Country,
        f.Shipping_Status,
        COUNT(f.Order_ID)       AS Total_Orders,
        SUM(f.Amount)           AS Total_Amount_Pending
    FROM dw.FACT_ORDER_SHIPPING f
    WHERE f.Shipping_Status = 'Pending'
    GROUP BY
        f.Country,
        f.Shipping_Status
    ORDER BY
        Total_Amount_Pending DESC;

    -- Return results to caller
    SELECT * FROM dw.RPT_Pending_By_Country ORDER BY Total_Amount_Pending DESC;

    PRINT 'RPT_Pending_By_Country refreshed: ' + CAST(@@ROWCOUNT AS VARCHAR) + ' rows.';
END;
GO
PRINT 'SP dw.USP_RPT_Pending_By_Country created.';


-- ── SP 2: Customer Product Summary (Requirement 2) ────────────────────────
CREATE OR ALTER PROCEDURE dw.USP_RPT_Customer_Product_Summary
AS
BEGIN
    SET NOCOUNT ON;

    TRUNCATE TABLE dw.RPT_Customer_Product_Summary;

    -- NOTE: Total_Quantity will be NULL for all rows — Quantity missing in source.
    -- The column is retained as a placeholder to be populated when data is sourced.
    INSERT INTO dw.RPT_Customer_Product_Summary
        (Customer_ID, Full_Name, Country, Age, Age_Group, Product,
         Total_Transactions, Total_Quantity, Total_Amount_Spent, Avg_Order_Value)
    SELECT
        dc.Customer_ID,
        dc.Full_Name,
        dc.Country,
        dc.Age,
        dc.Age_Group,
        f.Item                          AS Product,
        COUNT(f.Order_ID)               AS Total_Transactions,
        SUM(f.Quantity)                 AS Total_Quantity,      -- NULL (missing in source)
        SUM(f.Amount)                   AS Total_Amount_Spent,
        AVG(f.Amount)                   AS Avg_Order_Value
    FROM dw.FACT_ORDER_SHIPPING         f
    INNER JOIN dw.DIM_CUSTOMER          dc  ON  f.Customer_SK = dc.Customer_SK
    GROUP BY
        dc.Customer_ID, dc.Full_Name, dc.Country,
        dc.Age, dc.Age_Group, f.Item;

    SELECT * FROM dw.RPT_Customer_Product_Summary
    ORDER BY Customer_ID, Product;

    PRINT 'RPT_Customer_Product_Summary refreshed.';
END;
GO
PRINT 'SP dw.USP_RPT_Customer_Product_Summary created.';


-- ── SP 3: Max Product by Country (Requirement 3) ──────────────────────────
CREATE OR ALTER PROCEDURE dw.USP_RPT_Max_Product_By_Country
AS
BEGIN
    SET NOCOUNT ON;

    TRUNCATE TABLE dw.RPT_Max_Product_By_Country;

    -- ROW_NUMBER() ensures exactly 1 winner per country.
    -- To see ALL tied products, swap ROW_NUMBER() for RANK() below.
    ;WITH ProductRank AS (
        SELECT
            f.Country,
            f.Item                              AS Product,
            COUNT(f.Order_ID)                   AS Total_Orders,
            ROW_NUMBER() OVER (
                PARTITION BY f.Country
                ORDER BY COUNT(f.Order_ID) DESC
            )                                   AS Rnk
        FROM dw.FACT_ORDER_SHIPPING f
        GROUP BY f.Country, f.Item
    )
    INSERT INTO dw.RPT_Max_Product_By_Country
        (Country, Max_Purchased_Product, Total_Orders)
    SELECT
        Country,
        Product,
        Total_Orders
    FROM ProductRank
    WHERE Rnk = 1;

    SELECT * FROM dw.RPT_Max_Product_By_Country ORDER BY Country;

    PRINT 'RPT_Max_Product_By_Country refreshed.';
END;
GO
PRINT 'SP dw.USP_RPT_Max_Product_By_Country created.';


-- ── SP 4: Top Product by Age Group (Requirement 4) ────────────────────────
CREATE OR ALTER PROCEDURE dw.USP_RPT_Top_Product_By_Age_Group
AS
BEGIN
    SET NOCOUNT ON;

    TRUNCATE TABLE dw.RPT_Top_Product_By_Age_Group;

    ;WITH AgeProductRank AS (
        SELECT
            f.Age_Group,
            f.Item                              AS Product,
            COUNT(f.Order_ID)                   AS Total_Orders,
            ROW_NUMBER() OVER (
                PARTITION BY f.Age_Group
                ORDER BY COUNT(f.Order_ID) DESC
            )                                   AS Rnk
        FROM dw.FACT_ORDER_SHIPPING f
        GROUP BY f.Age_Group, f.Item
    )
    INSERT INTO dw.RPT_Top_Product_By_Age_Group
        (Age_Group, Most_Purchased_Product, Total_Orders)
    SELECT
        Age_Group,
        Product,
        Total_Orders
    FROM AgeProductRank
    WHERE Rnk = 1;

    SELECT * FROM dw.RPT_Top_Product_By_Age_Group ORDER BY Age_Group;

    PRINT 'RPT_Top_Product_By_Age_Group refreshed.';
END;
GO
PRINT 'SP dw.USP_RPT_Top_Product_By_Age_Group created.';


-- ── SP 5: Minimum Country Sales (Requirement 5) ───────────────────────────
CREATE OR ALTER PROCEDURE dw.USP_RPT_Min_Country_Sales
AS
BEGIN
    SET NOCOUNT ON;

    TRUNCATE TABLE dw.RPT_Min_Country_Sales;

    -- Ranks ALL countries ascending so rank 1 = lowest activity.
    -- Use TOP 1 query below to get only the single minimum country.
    INSERT INTO dw.RPT_Min_Country_Sales
        (Rank_Position, Country, Total_Transactions, Total_Sales_Amount, Avg_Order_Value)
    SELECT
        RANK() OVER (ORDER BY COUNT(f.Order_ID) ASC, SUM(f.Amount) ASC) AS Rank_Position,
        f.Country,
        COUNT(f.Order_ID)       AS Total_Transactions,
        SUM(f.Amount)           AS Total_Sales_Amount,
        AVG(f.Amount)           AS Avg_Order_Value
    FROM dw.FACT_ORDER_SHIPPING f
    GROUP BY f.Country;

    -- Show full ranking (rank 1 = minimum)
    SELECT * FROM dw.RPT_Min_Country_Sales ORDER BY Rank_Position;

    -- Show only the single minimum country
    SELECT TOP 1
        Country,
        Total_Transactions,
        Total_Sales_Amount
    FROM dw.RPT_Min_Country_Sales
    ORDER BY Rank_Position;

    PRINT 'RPT_Min_Country_Sales refreshed.';
END;
GO
PRINT 'SP dw.USP_RPT_Min_Country_Sales created.';


PRINT '====== SECTION 5 COMPLETE: All 5 business requirement SPs created ======';
GO


/*
================================================================================
  SECTION 6 — QA STORED PROCEDURE
  Runs 12 automated test cases against the warehouse tables.
  Results saved to dw.RPT_QA_Results.
  Every test must show Status = PASS.
================================================================================
*/

CREATE OR ALTER PROCEDURE dw.USP_QA_Run_All_Tests
AS
BEGIN
    SET NOCOUNT ON;

    TRUNCATE TABLE dw.RPT_QA_Results;

    DECLARE @Expected   NVARCHAR(50);
    DECLARE @Actual     NVARCHAR(50);
    DECLARE @Status     NVARCHAR(10);
    DECLARE @Val        INT;

    -- ── TEST 1: FACT row count matches source [Order] ────────────────────
    SET @Expected = '250';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 250 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (1, 'FACT row count = 250', @Expected, @Actual, @Status);

    -- ── TEST 2: No NULL Customer_SK in FACT ──────────────────────────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING WHERE Customer_SK IS NULL);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (2, 'No NULL Customer_SK in FACT', @Expected, @Actual, @Status);

    -- ── TEST 3: No NULL Product_SK in FACT ───────────────────────────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING WHERE Product_SK IS NULL);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (3, 'No NULL Product_SK in FACT', @Expected, @Actual, @Status);

    -- ── TEST 4: Amount > 0 for all FACT rows ─────────────────────────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING WHERE Amount IS NULL OR Amount <= 0);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (4, 'Amount > 0 for all rows', @Expected, @Actual, @Status);

    -- ── TEST 5: No duplicate Order_IDs in FACT ───────────────────────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM (
                        SELECT Order_ID FROM dw.FACT_ORDER_SHIPPING
                        GROUP BY Order_ID HAVING COUNT(*) > 1) x);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (5, 'No duplicate Order_ID in FACT', @Expected, @Actual, @Status);

    -- ── TEST 6: Shipping_Status only valid values ─────────────────────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING
                     WHERE Shipping_Status NOT IN ('Pending','Delivered')
                       AND Shipping_Status IS NOT NULL);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (6, 'Shipping_Status only Pending or Delivered', @Expected, @Actual, @Status);

    -- ── TEST 7: Age_Group 'Under 30' correct (Age < 30 only) ─────────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING f
                     INNER JOIN dw.DIM_CUSTOMER dc ON f.Customer_SK = dc.Customer_SK
                     WHERE dc.Age >= 30 AND f.Age_Group = 'Under 30');
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (7, 'Age_Group Under 30 correctly assigned', @Expected, @Actual, @Status);

    -- ── TEST 8: Age_Group '30 and Above' correct (Age >= 30 only) ────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING f
                     INNER JOIN dw.DIM_CUSTOMER dc ON f.Customer_SK = dc.Customer_SK
                     WHERE dc.Age < 30 AND f.Age_Group = '30 and Above');
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (8, 'Age_Group 30 and Above correctly assigned', @Expected, @Actual, @Status);

    -- ── TEST 9: FK integrity — Customer_SK all valid ──────────────────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING f
                     LEFT JOIN dw.DIM_CUSTOMER dc ON f.Customer_SK = dc.Customer_SK
                     WHERE dc.Customer_SK IS NULL);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (9, 'FK integrity: all Customer_SK valid', @Expected, @Actual, @Status);

    -- ── TEST 10: FK integrity — Product_SK all valid ──────────────────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING f
                     LEFT JOIN dw.DIM_PRODUCT dp ON f.Product_SK = dp.Product_SK
                     WHERE dp.Product_SK IS NULL);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (10, 'FK integrity: all Product_SK valid', @Expected, @Actual, @Status);

    -- ── TEST 11: Country denormalisation matches DIM_CUSTOMER ─────────────
    SET @Expected = '0';
    SET @Val      = (SELECT COUNT(*) FROM dw.FACT_ORDER_SHIPPING f
                     INNER JOIN dw.DIM_CUSTOMER dc ON f.Customer_SK = dc.Customer_SK
                     WHERE f.Country <> dc.Country);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 0 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (11, 'Country in FACT matches DIM_CUSTOMER', @Expected, @Actual, @Status);

    -- ── TEST 12: DIM_PRODUCT has exactly 8 rows ───────────────────────────
    SET @Expected = '8';
    SET @Val      = (SELECT COUNT(*) FROM dw.DIM_PRODUCT);
    SET @Actual   = CAST(@Val AS NVARCHAR);
    SET @Status   = CASE WHEN @Val = 8 THEN 'PASS' ELSE 'FAIL' END;
    INSERT INTO dw.RPT_QA_Results (Test_ID, Test_Name, Expected_Result, Actual_Result, Status)
    VALUES (12, 'DIM_PRODUCT has 8 rows', @Expected, @Actual, @Status);

    -- Show results — all must show PASS
    SELECT
        Test_ID,
        Test_Name,
        Expected_Result,
        Actual_Result,
        Status,
        CASE WHEN Status = 'FAIL' THEN '*** ACTION REQUIRED ***' ELSE '' END AS Action
    FROM dw.RPT_QA_Results
    ORDER BY Test_ID;

    -- Summary line
    SELECT
        COUNT(*)                                                    AS Total_Tests,
        SUM(CASE WHEN Status = 'PASS' THEN 1 ELSE 0 END)           AS Passed,
        SUM(CASE WHEN Status = 'FAIL' THEN 1 ELSE 0 END)           AS Failed
    FROM dw.RPT_QA_Results;

    PRINT 'QA complete. Check Results tab — all Status must be PASS.';
END;
GO
PRINT 'SP dw.USP_QA_Run_All_Tests created.';
GO

/*
================================================================================
  SECTION 7 — BONUS KPI STORED PROCEDURES
================================================================================
*/

-- ── Bonus SP 1: Product Revenue Leaderboard ───────────────────────────────
CREATE OR ALTER PROCEDURE dw.USP_RPT_Product_Revenue
AS
BEGIN
    SET NOCOUNT ON;

    TRUNCATE TABLE dw.RPT_Product_Revenue;

    INSERT INTO dw.RPT_Product_Revenue
        (Revenue_Rank, Product_Name, Total_Orders, Total_Revenue, Avg_Order_Value)
    SELECT
        RANK() OVER (ORDER BY SUM(f.Amount) DESC)   AS Revenue_Rank,
        dp.Product_Name,
        COUNT(f.Order_ID)                           AS Total_Orders,
        SUM(f.Amount)                               AS Total_Revenue,
        AVG(f.Amount)                               AS Avg_Order_Value
    FROM dw.FACT_ORDER_SHIPPING     f
    INNER JOIN dw.DIM_PRODUCT       dp  ON  f.Product_SK = dp.Product_SK
    GROUP BY dp.Product_Name;

    SELECT * FROM dw.RPT_Product_Revenue ORDER BY Revenue_Rank;

    PRINT 'RPT_Product_Revenue refreshed.';
END;
GO


-- ── Bonus SP 2: Country Performance Dashboard ─────────────────────────────
CREATE OR ALTER PROCEDURE dw.USP_RPT_Country_Dashboard
AS
BEGIN
    SET NOCOUNT ON;

    TRUNCATE TABLE dw.RPT_Country_Dashboard;

    INSERT INTO dw.RPT_Country_Dashboard
        (Country, Total_Orders, Unique_Customers, Total_Revenue,
         Avg_Order_Value, Pending_Count, Delivered_Count, Pending_Pct)
    SELECT
        f.Country,
        COUNT(f.Order_ID)                                                           AS Total_Orders,
        COUNT(DISTINCT f.Customer_ID)                                               AS Unique_Customers,
        SUM(f.Amount)                                                               AS Total_Revenue,
        AVG(f.Amount)                                                               AS Avg_Order_Value,
        SUM(CASE WHEN f.Shipping_Status = 'Pending'   THEN 1 ELSE 0 END)           AS Pending_Count,
        SUM(CASE WHEN f.Shipping_Status = 'Delivered' THEN 1 ELSE 0 END)           AS Delivered_Count,
        CAST(
            100.0 * SUM(CASE WHEN f.Shipping_Status = 'Pending' THEN 1 ELSE 0 END)
                  / NULLIF(COUNT(f.Order_ID), 0)
        AS DECIMAL(5,2))                                                            AS Pending_Pct
    FROM dw.FACT_ORDER_SHIPPING f
    GROUP BY f.Country;

    SELECT * FROM dw.RPT_Country_Dashboard ORDER BY Total_Revenue DESC;

    PRINT 'RPT_Country_Dashboard refreshed.';
END;
GO


-- ── Bonus SP 3: Age Group Spend Analysis ──────────────────────────────────
CREATE OR ALTER PROCEDURE dw.USP_RPT_Age_Group_Spend
AS
BEGIN
    SET NOCOUNT ON;

    TRUNCATE TABLE dw.RPT_Age_Group_Spend;

    INSERT INTO dw.RPT_Age_Group_Spend
        (Age_Group, Unique_Customers, Total_Orders, Total_Revenue, Avg_Spend_Per_Order)
    SELECT
        f.Age_Group,
        COUNT(DISTINCT f.Customer_ID)   AS Unique_Customers,
        COUNT(f.Order_ID)               AS Total_Orders,
        SUM(f.Amount)                   AS Total_Revenue,
        AVG(f.Amount)                   AS Avg_Spend_Per_Order
    FROM dw.FACT_ORDER_SHIPPING f
    GROUP BY f.Age_Group;

    SELECT * FROM dw.RPT_Age_Group_Spend ORDER BY Age_Group;

    PRINT 'RPT_Age_Group_Spend refreshed.';
END;
GO

PRINT '====== SECTION 7 COMPLETE: Bonus KPI SPs created ======';
GO


/*
================================================================================
  SECTION 8 — MASTER STORED PROCEDURE
  Runs the FULL pipeline in a single call:
    - Refreshes all 5 business reports
    - Refreshes all 3 bonus reports
    - Runs all 12 QA tests
  Use this for scheduled automation or one-click refresh.

  USAGE: EXEC dw.USP_Master_Run_All;
================================================================================
*/

CREATE OR ALTER PROCEDURE dw.USP_Master_Run_All
AS
BEGIN
    SET NOCOUNT ON;

    PRINT '======================================================';
    PRINT ' MASTER PIPELINE STARTED: ' + CONVERT(VARCHAR, GETDATE(), 120);
    PRINT '======================================================';

    PRINT '>> Running Req 1: Pending By Country...';
    EXEC dw.USP_RPT_Pending_By_Country;

    PRINT '>> Running Req 2: Customer Product Summary...';
    EXEC dw.USP_RPT_Customer_Product_Summary;

    PRINT '>> Running Req 3: Max Product By Country...';
    EXEC dw.USP_RPT_Max_Product_By_Country;

    PRINT '>> Running Req 4: Top Product By Age Group...';
    EXEC dw.USP_RPT_Top_Product_By_Age_Group;

    PRINT '>> Running Req 5: Min Country Sales...';
    EXEC dw.USP_RPT_Min_Country_Sales;

    PRINT '>> Running Bonus: Product Revenue...';
    EXEC dw.USP_RPT_Product_Revenue;

    PRINT '>> Running Bonus: Country Dashboard...';
    EXEC dw.USP_RPT_Country_Dashboard;

    PRINT '>> Running Bonus: Age Group Spend...';
    EXEC dw.USP_RPT_Age_Group_Spend;

    PRINT '>> Running QA: All 12 Test Cases...';
    EXEC dw.USP_QA_Run_All_Tests;

    PRINT '======================================================';
    PRINT ' MASTER PIPELINE COMPLETE: ' + CONVERT(VARCHAR, GETDATE(), 120);
    PRINT '======================================================';
END;
GO
PRINT 'SP dw.USP_Master_Run_All created.';
GO


/*
================================================================================
  SECTION 9 — EXECUTE ALL STORED PROCEDURES
  Run this section to populate all output tables and see all report results.
================================================================================
*/

-- Option A: Run each SP individually (see results per report in SSMS)
EXEC dw.USP_RPT_Pending_By_Country;
EXEC dw.USP_RPT_Customer_Product_Summary;
EXEC dw.USP_RPT_Max_Product_By_Country;
EXEC dw.USP_RPT_Top_Product_By_Age_Group;
EXEC dw.USP_RPT_Min_Country_Sales;
EXEC dw.USP_RPT_Product_Revenue;
EXEC dw.USP_RPT_Country_Dashboard;
EXEC dw.USP_RPT_Age_Group_Spend;
EXEC dw.USP_QA_Run_All_Tests;
GO

-- Option B: Run everything in one call (master SP)
-- EXEC dw.USP_Master_Run_All;
-- GO


/*
================================================================================
  SECTION 10 — QUERY OUTPUT TABLES (read results any time after SPs have run)
  These tables are persistent — they hold the last run's results.
================================================================================
*/

-- Req 1: Pending amount by country
SELECT * FROM dw.RPT_Pending_By_Country         ORDER BY Total_Amount_Pending DESC;

-- Req 2: Customer + product summary
SELECT * FROM dw.RPT_Customer_Product_Summary   ORDER BY Customer_ID, Product;

-- Req 3: Max product per country
SELECT * FROM dw.RPT_Max_Product_By_Country     ORDER BY Country;

-- Req 4: Top product by age group
SELECT * FROM dw.RPT_Top_Product_By_Age_Group   ORDER BY Age_Group;

-- Req 5: Country with min transactions / sales
SELECT * FROM dw.RPT_Min_Country_Sales          ORDER BY Rank_Position;

-- Bonus: Product revenue leaderboard
SELECT * FROM dw.RPT_Product_Revenue            ORDER BY Revenue_Rank;

-- Bonus: Country dashboard
SELECT * FROM dw.RPT_Country_Dashboard          ORDER BY Total_Revenue DESC;

-- Bonus: Age group spend
SELECT * FROM dw.RPT_Age_Group_Spend            ORDER BY Age_Group;

-- QA: All test results
SELECT * FROM dw.RPT_QA_Results                 ORDER BY Test_ID;
GO


/*
================================================================================
  BLOCKED KPIs — DOCUMENTED FOR STAKEHOLDERS
  These queries are commented out intentionally.
  They show WHAT the business wants but CANNOT have until missing columns
  are added to the source system. Share with the data engineering team
  as a prioritised backlog of source system changes required.
================================================================================

-- BLOCKED 1: Delivery time / lead time
-- NEEDS: Order_Dt and Ship_Dt in source [Order] and Shipping tables
--
-- SELECT
--     AVG(DATEDIFF(DAY, Order_Dt, Ship_Dt))   AS Avg_Delivery_Days,
--     MAX(DATEDIFF(DAY, Order_Dt, Ship_Dt))   AS Max_Delivery_Days
-- FROM dw.FACT_ORDER_SHIPPING
-- WHERE Order_Dt IS NOT NULL AND Ship_Dt IS NOT NULL;


-- BLOCKED 2: Accurate per-order shipping status
-- NEEDS: Ship_ID column added to [Order] table so each order maps to one shipment
-- Current workaround joins on Customer_ID — unreliable for multi-order customers
-- 37 customers have both Pending and Delivered statuses in Shipping
--
-- SELECT o.Order_ID, s.Status
-- FROM [Order] o
-- INNER JOIN Shipping s ON o.Ship_ID = s.Shipping_ID;  -- Ship_ID does not exist yet


-- BLOCKED 3: Category-level reporting
-- NEEDS: Item_Category added to [Order] or a Product master table
--
-- SELECT Product_Category, SUM(Amount) AS Category_Revenue
-- FROM dw.FACT_ORDER_SHIPPING f
-- INNER JOIN dw.DIM_PRODUCT dp ON f.Product_SK = dp.Product_SK
-- GROUP BY Product_Category;


-- BLOCKED 4: Quantity / units sold
-- NEEDS: Quantity column in [Order] table
--
-- SELECT Item, SUM(Quantity) AS Units_Sold
-- FROM dw.FACT_ORDER_SHIPPING
-- GROUP BY Item ORDER BY Units_Sold DESC;


-- BLOCKED 5: Monthly / quarterly trends
-- NEEDS: Order_Dt in [Order] table
--
-- SELECT YEAR(Order_Dt) AS Yr, MONTH(Order_Dt) AS Mth, SUM(Amount) AS Revenue
-- FROM dw.FACT_ORDER_SHIPPING
-- WHERE Order_Dt IS NOT NULL
-- GROUP BY YEAR(Order_Dt), MONTH(Order_Dt)
-- ORDER BY Yr, Mth;

================================================================================
  END OF SCRIPT
================================================================================
*/