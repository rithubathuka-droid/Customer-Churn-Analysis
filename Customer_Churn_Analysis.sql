USE Customer_Churn_Analysis;
GO

-- ==========================================
-- 1. CHECK TOTAL NUMBER OF CUSTOMERS
-- ==========================================

SELECT COUNT(*) AS Total_Customers
FROM dbo.[Customer_Churn_Cleaning.xlsx];


-- ==========================================
-- 2. CHECK MISSING VALUES
-- ==========================================

SELECT
    SUM(CASE WHEN CustomerID IS NULL THEN 1 ELSE 0 END) AS Missing_CustomerID,
    SUM(CASE WHEN TotalCharges IS NULL
        OR LTRIM(RTRIM(TotalCharges)) = ''
        THEN 1 ELSE 0 END) AS Missing_TotalCharges
FROM dbo.[Customer_Churn_Cleaning.xlsx];


-- ==========================================
-- 3. CLEAN MISSING TOTAL CHARGES
-- ==========================================

UPDATE dbo.[Customer_Churn_Cleaning.xlsx]
SET TotalCharges = '0'
WHERE TotalCharges IS NULL
   OR LTRIM(RTRIM(TotalCharges)) = '';


-- ==========================================
-- 4. VERIFY MISSING VALUES
-- ==========================================

SELECT COUNT(*) AS Missing_TotalCharges
FROM dbo.[Customer_Churn_Cleaning.xlsx]
WHERE TotalCharges IS NULL
   OR LTRIM(RTRIM(TotalCharges)) = '';


-- ==========================================
-- 5. CHECK DUPLICATE CUSTOMER IDs
-- ==========================================

SELECT
    CustomerID,
    COUNT(*) AS Duplicate_Count
FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY CustomerID
HAVING COUNT(*) > 1;


-- ==========================================
-- 6. CHECK TOTAL RECORDS
-- ==========================================

SELECT COUNT(*) AS Total_Records
FROM dbo.[Customer_Churn_Cleaning.xlsx];


-- ==========================================
-- 7. OVERALL CUSTOMER CHURN ANALYSIS
-- ==========================================

SELECT
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    SUM(CASE WHEN Churn = 'No'
        THEN 1 ELSE 0 END) AS Retained_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx];


-- ==========================================
-- 8. CHURN BY CONTRACT TYPE
-- ==========================================

SELECT
    Contract,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY Contract
ORDER BY Churn_Rate DESC;


-- ==========================================
-- 9. CHURN BY INTERNET SERVICE
-- ==========================================

SELECT
    InternetService,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY InternetService
ORDER BY Churn_Rate DESC;


-- ==========================================
-- 10. CHURN BY GENDER
-- ==========================================

SELECT
    gender,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY gender;


-- ==========================================
-- 11. CHURN BY PAYMENT METHOD
-- ==========================================

SELECT
    PaymentMethod,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY PaymentMethod
ORDER BY Churn_Rate DESC;


-- ==========================================
-- 12. CHURN BY TENURE GROUP
-- ==========================================

SELECT
    CASE
        WHEN tenure BETWEEN 0 AND 12
            THEN '0-12 Months'
        WHEN tenure BETWEEN 13 AND 24
            THEN '13-24 Months'
        WHEN tenure BETWEEN 25 AND 48
            THEN '25-48 Months'
        ELSE '49-72 Months'
    END AS Tenure_Group,

    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY
    CASE
        WHEN tenure BETWEEN 0 AND 12
            THEN '0-12 Months'
        WHEN tenure BETWEEN 13 AND 24
            THEN '13-24 Months'
        WHEN tenure BETWEEN 25 AND 48
            THEN '25-48 Months'
        ELSE '49-72 Months'
    END
ORDER BY MIN(tenure);


-- ==========================================
-- 13. CHURN BY MONTHLY CHARGES
-- ==========================================

SELECT
    CASE
        WHEN TRY_CONVERT(FLOAT, MonthlyCharges) < 35
            THEN 'Low Charges'
        WHEN TRY_CONVERT(FLOAT, MonthlyCharges) < 70
            THEN 'Medium Charges'
        ELSE 'High Charges'
    END AS Charge_Group,

    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY
    CASE
        WHEN TRY_CONVERT(FLOAT, MonthlyCharges) < 35
            THEN 'Low Charges'
        WHEN TRY_CONVERT(FLOAT, MonthlyCharges) < 70
            THEN 'Medium Charges'
        ELSE 'High Charges'
    END;


-- ==========================================
-- 14. AVERAGE MONTHLY CHARGES BY CHURN
-- ==========================================

SELECT
    Churn,
    COUNT(*) AS Total_Customers,

    CAST(
        AVG(TRY_CONVERT(FLOAT, MonthlyCharges))
        AS DECIMAL(10,2)
    ) AS Average_Monthly_Charges

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY Churn;


-- ==========================================
-- 15. TOP 10 CUSTOMERS BY MONTHLY CHARGES
-- ==========================================

SELECT TOP 10
    CustomerID,
    Contract,
    MonthlyCharges,
    Churn

FROM dbo.[Customer_Churn_Cleaning.xlsx]
ORDER BY TRY_CONVERT(FLOAT, MonthlyCharges) DESC;


-- ==========================================
-- 16. AVERAGE TENURE ANALYSIS
-- ==========================================

SELECT
    CAST(AVG(CAST(tenure AS FLOAT))
        AS DECIMAL(10,2)) AS Average_Tenure,

    MIN(tenure) AS Minimum_Tenure,

    MAX(tenure) AS Maximum_Tenure

FROM dbo.[Customer_Churn_Cleaning.xlsx];


-- ==========================================
-- 17. CHURN BY SENIOR CITIZEN
-- ==========================================

SELECT
    SeniorCitizen,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY SeniorCitizen;


-- ==========================================
-- 18. CHURN BY PARTNER
-- ==========================================

SELECT
    Partner,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY Partner;


-- ==========================================
-- 19. CHURN BY DEPENDENTS
-- ==========================================

SELECT
    Dependents,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY Dependents;


-- ==========================================
-- 20. CHURN BY ONLINE SECURITY
-- ==========================================

SELECT
    OnlineSecurity,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY OnlineSecurity;


-- ==========================================
-- 21. CHURN BY TECH SUPPORT
-- ==========================================

SELECT
    TechSupport,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1.0 ELSE 0 END)
        AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY TechSupport;


-- ==========================================
-- 22. CHURN BY PAPERLESS BILLING
-- ==========================================

SELECT
    PaperlessBilling,
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate

FROM dbo.[Customer_Churn_Cleaning.xlsx]
GROUP BY PaperlessBilling;


-- ==========================================
-- 23. FINAL CUSTOMER SUMMARY
-- ==========================================

SELECT
    COUNT(*) AS Total_Customers,

    SUM(CASE WHEN Churn = 'Yes'
        THEN 1 ELSE 0 END) AS Churned_Customers,

    SUM(CASE WHEN Churn = 'No'
        THEN 1 ELSE 0 END) AS Retained_Customers,

    CAST(
        SUM(CASE WHEN Churn = 'Yes'
            THEN 1.0 ELSE 0 END)
        / COUNT(*) * 100
        AS DECIMAL(5,2)
    ) AS Churn_Rate,

    CAST(AVG(CAST(tenure AS FLOAT))
        AS DECIMAL(10,2)) AS Average_Tenure,

    CAST(AVG(TRY_CONVERT(FLOAT, MonthlyCharges))
        AS DECIMAL(10,2)) AS Average_Monthly_Charges

FROM dbo.[Customer_Churn_Cleaning.xlsx];

GO
