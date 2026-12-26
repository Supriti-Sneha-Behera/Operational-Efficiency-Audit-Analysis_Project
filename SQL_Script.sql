SELECT * 
FROM operationalefficencyaudit_analysis.customer_data
;

#---LOAD THE DATA---
LOAD DATA LOCAL INFILE 'C:/Users/SUPRITI SNEHA BEHERA/Downloads/CustomerData_Excel_File.csv'
INTO TABLE customer_data
FIELDS TERMINATED BY ','
ENCLOSED BY '"'
LINES TERMINATED BY '\r\n'
IGNORE 1 ROWS
(Application_ID, Age, Gender, Martial_Status, Education_Level, 
 Employement_Status, Job_Experience_Years, Annual_Income, Monthly_Income, 
 Credit_Score, Credit_History_Years, Existing_Loans, Late_Payments_Last_2_Years, 
 Loan_Amount, Loan_Term_Months, Loan_Purpose, Interest_Rate, Savings_Balance, 
 Checking_Balance, Total_Assets, Total_Liabilites, Monthly_Debt_Payment, 
 Property_Ownership, Residential_Status, Dependents, Co_Applicant, Collateral, 
 Application_Channel, Region, Bank_Account_Age_Years, Risk_Score, Default_Risk, 
 Approved_Amount, Loan_Approved, Is_Currently_Employed, Previous_Loan_Status, 
 Debt_To_Income_Ratio, Opened_Before_Age_18)
;
 
#---COUNT THE NO.OF ROWS---
SELECT COUNT(*)
FROM operationalefficencyaudit_analysis.customer_data
;
 
#---CHECK FOR NULL VALUES---
SELECT *
FROM operationalefficencyaudit_analysis.customer_data
WHERE Application_ID IS NULL
   OR Age IS NULL
   OR Gender IS NULL
   OR Martial_Status IS NULL
   OR Education_Level IS NULL
   OR Employement_Status IS NULL
   OR Job_Experience_Years IS NULL
   OR Annual_Income IS NULL
   OR Monthly_Income IS NULL
   OR Credit_Score IS NULL
   OR Credit_History_Years IS NULL
   OR Existing_Loans IS NULL
   OR Late_Payments_Last_2_Years IS NULL
   OR Loan_Amount IS NULL
   OR Loan_Term_Months IS NULL
   OR Loan_Purpose IS NULL
   OR Interest_Rate IS NULL
   OR Savings_Balance IS NULL
   OR Checking_Balance IS NULL
   OR Total_Assets IS NULL
   OR Total_Liabilites IS NULL
   OR Monthly_Debt_Payment IS NULL
   OR Property_Ownership IS NULL
   OR Residential_Status IS NULL
   OR Dependents IS NULL
   OR Co_Applicant IS NULL
   OR Collateral IS NULL
   OR Application_Channel IS NULL
   OR Region IS NULL
   OR Bank_Account_Age_Years IS NULL
   OR Risk_Score IS NULL
   OR Default_Risk IS NULL
   OR Approved_Amount IS NULL
   OR Loan_Approved IS NULL
   OR Is_Currently_Employed IS NULL
   OR Previous_Loan_Status IS NULL
   OR Debt_To_Income_Ratio IS NULL
   OR Opened_Before_Age_18 IS NULL
;

#---TOTAL APPROVED LOANS VS REJECTED LOANS AND THEIR %---
SELECT COUNT(*) AS Total_Applications,
    SUM(CASE WHEN Loan_Approved = 'Approved' THEN 1 ELSE 0 END) AS Approved_Loans,
    SUM(CASE WHEN Loan_Approved = 'Rejected' THEN 1 ELSE 0 END) AS Rejected_Loans,
    ROUND(SUM(CASE WHEN Loan_Approved = 'Approved' THEN 1 ELSE 0 END) * 100.0 / COUNT(*), 2) AS Approval_Rate_Perct,
    ROUND(SUM(CASE WHEN Loan_Approved = 'Rejected' THEN 1 ELSE 0 END) * 100.0 / COUNT(*), 2) AS Rejection_Rate_Perct
FROM customer_data
;

#---TOTAL REQUESTED LOAN MONEY VS APPROVED LOAN MONEY AND THE UNAPPROVED MONEY GAP---
SELECT
    ROUND(SUM(Loan_Amount), 2) AS Total_Requested_Amount,
    ROUND(SUM(Approved_Amount), 2) AS Total_Approved_Amount,
    ROUND(SUM(GREATEST(Loan_Amount - Approved_Amount, 0)), 2) AS Unapproved_Amount_Gap
FROM customer_data
;

#---TOTAL LOAN APPLICATIONS AND AVG LOAN AMOUNT BY REGION---
SELECT
    Region,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Loan_Amount), 2) AS Avg_Loan_Amount
FROM customer_data
GROUP BY Region
ORDER BY Total_Applications DESC
;

#---TOTAL LOAN APPLICATIONS AND AVG LOAN AMOUNT BY APPLICATION CHANNEL---
SELECT
    Application_Channel,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Loan_Amount), 2) AS Avg_Loan_Amount
FROM customer_data
GROUP BY Application_Channel
ORDER BY Total_Applications DESC
;

#---TOTAL LOAN APPLICATIONS AND AVERAGE LOAN AMOUNT REQUESTED FOR EACH LOAN PURPOSE---
SELECT
    Loan_Purpose,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Loan_Amount), 2) AS Avg_Loan_Amount
FROM customer_data
GROUP BY Loan_Purpose
ORDER BY Avg_Loan_Amount DESC
;

#---TOTAL LOAN APPLICATIONS BY DEFAULT RISK AND AVERAGE RISK SCORE TIER---
SELECT
    Default_Risk,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Risk_Score), 2) AS Avg_Risk_Score
FROM customer_data
GROUP BY Default_Risk
ORDER BY Avg_Risk_Score DESC
;

#---TOTAL LOAN APPLICATIONS OF CURRENTLY EMPLOYED APPLICANTS VS NOT, BROKEN DOWN BY EMPLOYEMENT STATUS---
SELECT
    Is_Currently_Employed,
    Employement_Status,
    COUNT(*) AS Total_Applications
FROM customer_data
GROUP BY Is_Currently_Employed, Employement_Status
ORDER BY Total_Applications DESC
;

#---APPROVAL VS REJECTION % ACROSS EACH APPLICATION CHANNEL---
SELECT
    Application_Channel,
    COUNT(*) AS Total_Applications,
    SUM(CASE WHEN Loan_Approved = 'Approved' THEN 1 ELSE 0 END) AS Approved_Count,
    SUM(CASE WHEN Loan_Approved = 'Rejected' THEN 1 ELSE 0 END) AS Rejected_Count,
    ROUND(100.0 * SUM(CASE WHEN Loan_Approved = 'Approved' THEN 1 ELSE 0 END) / COUNT(*), 2) AS Approval_Rate_Perct,
    ROUND(100.0 * SUM(CASE WHEN Loan_Approved = 'Rejected' THEN 1 ELSE 0 END) / COUNT(*), 2) AS Rejection_Rate_Perct
FROM customer_data
GROUP BY Application_Channel
ORDER BY Rejection_Rate_Perct DESC
;

#---TOTAL REQUESTED LOAN MONEY VS APPROVED LOAN MONEY AND THE UNAPPROVED MONEY GAP BY LOAN PURPOSE---
SELECT
    Loan_Purpose,
    COUNT(*) AS Approved_Loans,
    ROUND(SUM(Loan_Amount), 2) AS Total_Requested_Amount,
    ROUND(SUM(Approved_Amount), 2) AS Total_Approved_Amount,
    ROUND(SUM(Loan_Amount - Approved_Amount), 2) AS Total_Funding_Gap
FROM customer_data
WHERE Loan_Approved = 'Approved'
GROUP BY Loan_Purpose
ORDER BY Total_Funding_Gap DESC
;

#---TOTAL LOAN APPLICATIONS ACCORDING TO PREVIOUS LOAN STATUS, LATE PAYMENTS OF 2 YEARS AND APPROVAL RATE---
SELECT
    Previous_Loan_Status,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Late_Payments_Last_2_Years), 2) AS Avg_Late_Payments_of_2yrs,
    ROUND(100.0 * SUM(CASE WHEN Loan_Approved = 'Approved' THEN 1 ELSE 0 END) / COUNT(*), 2) AS Approval_Rate_Perct
FROM customer_data
GROUP BY Previous_Loan_Status
ORDER BY Approval_Rate_Perct DESC
;

#---TOTAL LOAN APPLICATIONS BY DTI RATIO, MONTHLY INCOME, MONTHLY DEBT PAYMENT AND REJECTION RATE---
SELECT
    CASE
        WHEN Debt_To_Income_Ratio < 10 THEN '01. Very Low (<10%)'
        WHEN Debt_To_Income_Ratio <= 20 THEN '02. Low (10-20%)'
        WHEN Debt_To_Income_Ratio <= 35 THEN '03. Moderate (20-35%)'
        ELSE '04. High (>35%)'
    END AS DTI_Tier,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Monthly_Income), 2) AS Avg_Monthly_Income,
    ROUND(AVG(Monthly_Debt_Payment), 2) AS Avg_Monthly_Debt_Payment,
    ROUND(100.0 * SUM(CASE WHEN Loan_Approved = 'Rejected' THEN 1 ELSE 0 END) / COUNT(*), 2) AS Rejection_Rate_Perct
FROM customer_data
GROUP BY DTI_Tier
ORDER BY Rejection_Rate_Perct DESC
;

#---TOTAL LOAN APPLICATIONS BY COLLATERAL, CO-APPLICANT, AVG INTEREST RATE AND APPROVAL RATE---
SELECT
    Collateral,
    Co_Applicant,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Interest_Rate), 2) AS Avg_Interest_Rate,
    ROUND(100.0 * SUM(CASE WHEN Loan_Approved = 'Approved' THEN 1 ELSE 0 END) / COUNT(*), 2) AS Approval_Rate_Perct
FROM customer_data
GROUP BY Collateral, Co_Applicant
ORDER BY Approval_Rate_Perct DESC
;

#---TOTAL LOAN APPLICATIONS ACCORDING PROPERTY OWNERSHIP, RESIDENTIAL STATUS BY AVG TOTAL ASSESTS AND TOTAL LIABILITES---
SELECT
    Property_Ownership,
    Residential_Status,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Total_Assets), 2) AS Avg_Assets,
    ROUND(AVG(Total_Liabilites), 2) AS Avg_Liabilites,
    ROUND(AVG(Total_Assets - Total_Liabilites), 2) AS Avg_Net_Worth_Proxy
FROM customer_data
GROUP BY Property_Ownership, Residential_Status
ORDER BY Avg_Net_Worth_Proxy DESC
;

#---TOTAL LOAN APPLICATIONS WITH ACCOUNTS OPENED BEFORE 18, BANK ACOUNT AGE YEARS, CREDIT HISTORY YEARS AND CREDIT SCORE---
SELECT
    Opened_Before_Age_18,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Bank_Account_Age_Years), 2) AS Avg_Bank_Account_Age_Yrs,
    ROUND(AVG(Credit_History_Years), 2) AS Avg_Credit_History_Yrs,
    ROUND(AVG(Credit_Score), 2) AS Avg_Credit_Score
FROM customer_data
GROUP BY Opened_Before_Age_18
ORDER BY Avg_Credit_Score DESC
;

#---TOTAL LOAN APPLICATIONS ACCORDING TO EDUCATION LEVEL,MARITIAL STATUS BY AVERAGE ANNUAL INCOME AND DEPENDENTS---
SELECT
    Education_Level,
    Martial_Status,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Annual_Income), 2) AS Avg_Annual_Income,
    ROUND(AVG(Dependents), 2) AS Avg_Dependents
FROM customer_data
GROUP BY Education_Level, Martial_Status
ORDER BY Avg_Annual_Income DESC
;

#---TOTAL LOAN APPLICATIONS BY JOB EXPERIENCE YEARS,ANNUAL INCOME AND GENDER---
SELECT
    CASE
        WHEN Job_Experience_Years <= 2 THEN '01. 0-2 yrs'
        WHEN Job_Experience_Years <= 5 THEN '02. 3-5 yrs'
        WHEN Job_Experience_Years <= 10 THEN '03. 6-10 yrs'
        WHEN Job_Experience_Years <= 20 THEN '04. 11-20 yrs'
        ELSE '05. 20+ yrs'
    END AS Experience_Tier,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Annual_Income), 2) AS Avg_Annual_Income,
    ROUND(100.0 * SUM(CASE WHEN Loan_Approved = 'Approved' THEN 1 ELSE 0 END) / COUNT(*), 2) AS Approval_Rate_Perct
FROM customer_data
GROUP BY Experience_Tier
ORDER BY Approval_Rate_Perct DESC
;

#---WITH EACH REGION, RANK EVERY APPLICATION CHANNEL BY TOTAL LOAN AMOUNT AND PERCENTAGE---
WITH Regional_Channel AS (
    SELECT
        Region,
        Application_Channel,
        COUNT(*) AS Application_Count,
        SUM(Loan_Amount) AS Channel_Loan_Amount
    FROM customer_data
    GROUP BY Region, Application_Channel
)
SELECT
    Region,
    DENSE_RANK() OVER (PARTITION BY Region ORDER BY Channel_Loan_Amount DESC) AS Rank_In_Region,
    Application_Channel,
    Application_Count,
    ROUND(Channel_Loan_Amount, 2) AS Channel_Loan_Amount,
    ROUND(
        100.0 * Channel_Loan_Amount / SUM(Channel_Loan_Amount) OVER (PARTITION BY Region),
        2
    ) AS Perct_oF_Region_Volume
FROM Regional_Channel
ORDER BY Region, Rank_In_Region
;

#---WHICH LOAN PURPOSE AND REGION HAVE THE HIGH DEFAULT RISK ON THE REQUESTED LOAN AMOUNT---
WITH High_Risk_Seg AS (
    SELECT
        Region,
        Loan_Purpose,
        COUNT(*) AS High_Risk_Applications,
        SUM(Loan_Amount) AS High_Risk_Amount
    FROM customer_data
    WHERE Default_Risk = 'High'
    GROUP BY Region, Loan_Purpose
)
SELECT
    Region,
    Loan_Purpose,
    High_Risk_Applications,
    ROUND(High_Risk_Amount, 2) AS High_Risk_Amount,
    ROUND(
        100.0 * High_Risk_Amount / SUM(High_Risk_Amount) OVER (),
        2
    ) AS Share_Perct,
    ROUND(
        100.0 * SUM(High_Risk_Amount) OVER (ORDER BY High_Risk_Amount DESC)
        / SUM(High_Risk_Amount) OVER (),
        2
    ) AS Cumulative_Share_Perct
FROM High_Risk_Seg
ORDER BY High_Risk_Amount DESC
;

#---TOTAL APPROVED APPLICATIONS WHERE DEFAULT RISK IS HIGH, CREDIT SCORE IS LESS, IS CURRENTLY UNEMPLOYED, 
#---PREVIOUS LOAN DEFAULTED AND CALCULATE THE TOTAL APPROVED AMOUNT BY APPLICATION CHANNEL
SELECT
    Application_Channel,
    COUNT(*) AS Approved_Applications,
    ROUND(SUM(Approved_Amount), 2) AS Total_Approved_Amount,
    ROUND(AVG(Risk_Score), 2) AS Avg_Risk_Score,
    ROUND(AVG(Credit_Score), 2) AS Avg_Credit_Score
FROM customer_data
WHERE Loan_Approved = 'Approved'
  AND Default_Risk = 'High'
  AND (
      Credit_Score < 600
      OR Is_Currently_Employed = 'No'
      OR Previous_Loan_Status = 'Defaulted'
  )
GROUP BY Application_Channel
ORDER BY Total_Approved_Amount DESC
;

#---HOW MUCH (SAVINGS + CHECKING BALANCE) AND NET ASSEST(TOTAL ASSETS - TOTAL LIABILITES)
WITH Savings_Metrics AS (
    SELECT
        Employement_Status,
        (Savings_Balance + Checking_Balance) AS Total_Savings,
        (Total_Assets - Total_Liabilites) AS Net_Savings_Value,
        CASE
            WHEN (Savings_Balance + Checking_Balance) < (0.10 * Loan_Amount) THEN 1
            ELSE 0
        END AS Low_Savings_Flag
    FROM customer_data
)
SELECT
    Employement_Status,
    COUNT(*) AS Total_Applications,
    ROUND(AVG(Total_Savings), 2) AS Avg_Total_Savings,
    ROUND(AVG(Net_Savings_Value), 2) AS Avg_Net_Savings_Value,
    ROUND(100.0 * SUM(Low_Savings_Flag) / COUNT(*), 2) AS Perct_Low_Savings_Under_10Perct
FROM Savings_Metrics
GROUP BY Employement_Status
ORDER BY Perct_Low_Savings_Under_10Perct DESC
;

#---THE COST OF REJECTED APPLICATIONS BY APPLICATION CHANNEL AND LOAN PURPOSE AND 20 % IMPROVEMNT MODEL---
WITH Friction_Base AS (
    SELECT
        Application_Channel,
        Loan_Purpose,
        COUNT(*) AS Total_Applications,
        SUM(CASE WHEN Loan_Approved = 'Rejected' THEN 1 ELSE 0 END) AS Rejected_Applications
    FROM customer_data
    GROUP BY Application_Channel, Loan_Purpose
),
Cost_Model AS (
    SELECT
        Application_Channel,
        Loan_Purpose,
        Total_Applications,
        Rejected_Applications,
        (Rejected_Applications * 40.00) AS Current_Rework_Cost,
        (Rejected_Applications * 40.00) * 0.20 AS Required_20Perct_Cost_Reduction,
        (Rejected_Applications * 40.00) * 0.80 AS Post_20Perct_Improvement_Cost
    FROM Friction_Base
)
SELECT
    Application_Channel,
    Loan_Purpose,
    Total_Applications,
    Rejected_Applications,
    ROUND(Current_Rework_Cost, 2) AS Current_Rework_Cost,
    ROUND(Required_20Perct_Cost_Reduction, 2) AS Savings_At_20Perct_Improvement,
    ROUND(Post_20Perct_Improvement_Cost, 2) AS Target_Cost_After_20Perct
FROM Cost_Model
ORDER BY Current_Rework_Cost DESC
LIMIT 15
;

#---COMPARE AVG RISK SCORE OF EACH APPLICATION TO THE OVERALL AVERAGE SCORE---
WITH Channel_Risk AS (
    SELECT
        Application_Channel,
        COUNT(*) AS Total_Applications,
        AVG(Risk_Score) AS Channel_Avg_Risk_Score,
        SUM(Risk_Score) AS Channel_Risk_Sum
    FROM customer_data
    GROUP BY Application_Channel
)
SELECT
    Application_Channel,
    Total_Applications,
    ROUND(Channel_Avg_Risk_Score, 2) AS Channel_Avg_Risk_Score,
    ROUND(
        1.0 * SUM(Channel_Risk_Sum) OVER () / NULLIF(SUM(Total_Applications) OVER (), 0),
        2
    ) AS Weighted_Portfolio_Avg_Risk_Score
FROM Channel_Risk
ORDER BY Channel_Avg_Risk_Score DESC
;
