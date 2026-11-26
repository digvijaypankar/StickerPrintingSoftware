-- ==============================================================================
-- SQL Server Stored Procedure and Schema for Warehouse Direct Sale Invoice Labels
-- Instance: DIGVIJAY-PANKAR
-- Database: Global_Infotech_Billing (or your target billing database)
-- ==============================================================================

USE [Global_Infotech_Billing];
GO

-- 1. Ensure Table Exists for Direct Sale Invoices (if not using existing ERP table)
IF NOT EXISTS (SELECT * FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = 'dbo' AND TABLE_NAME = 'DirectSaleInvoices')
BEGIN
    CREATE TABLE dbo.DirectSaleInvoices (
        ID INT IDENTITY(1,1) PRIMARY KEY,
        InvoiceNo VARCHAR(50) NOT NULL,
        InvoiceDate DATETIME DEFAULT GETDATE(),
        ItemCode VARCHAR(50) NOT NULL,
        ItemName NVARCHAR(250) NOT NULL,
        Quantity INT NOT NULL DEFAULT 1,
        CustomerName NVARCHAR(150) NULL,
        Status VARCHAR(30) DEFAULT 'Ready for Dispatch',
        CreatedDate DATETIME DEFAULT GETDATE()
    );

    CREATE NONCLUSTERED INDEX IX_DirectSaleInvoices_InvNo ON dbo.DirectSaleInvoices (InvoiceNo);
    CREATE NONCLUSTERED INDEX IX_DirectSaleInvoices_ItemCode ON dbo.DirectSaleInvoices (ItemCode);

    -- Seed Initial Warehouse Dispatch Records
    INSERT INTO dbo.DirectSaleInvoices (InvoiceNo, InvoiceDate, ItemCode, ItemName, Quantity, CustomerName, Status)
    VALUES 
    ('INV-2026-9001', GETDATE(), 'ITM-PUMP-01', 'Submersible Monobloc Pump 1.5HP Single Phase', 15, 'Apex Engineering Ltd', 'Ready for Dispatch'),
    ('INV-2026-9002', GETDATE(), 'ITM-VALVE-04', 'High Pressure Brass Ball Valve 25mm Female', 40, 'Continental Spares Corp', 'Ready for Dispatch'),
    ('INV-2026-9003', GETDATE(), 'ITM-IMPL-88', 'Stainless Steel Rotor Impeller Shaft 304 Grade', 25, 'Precision Hydro Tech', 'Ready for Dispatch'),
    ('INV-2026-9004', GETDATE(), 'ITM-SEAL-12', 'Mechanical Face Seal Carbon/Silicon Carbide', 60, 'Global Fluid Systems', 'Ready for Dispatch'),
    ('INV-2026-9005', GETDATE(), 'ITM-FLNG-99', 'Forged Carbon Steel Blind Flange Class 150', 30, 'Industrial Piping Works', 'Ready for Dispatch'),
    ('INV-2026-9006', GETDATE(), 'ITM-MOTR-35', 'Three Phase TEFC Induction Motor 3.7kW 4-Pole', 10, 'Western Distributers', 'Ready for Dispatch');

    PRINT 'DirectSaleInvoices table and seed data created successfully.';
END
ELSE
BEGIN
    PRINT 'DirectSaleInvoices table already exists.';
END
GO

-- 2. Stored Procedure: usp_GetRecentDirectSaleInvoices
-- Fetches recent direct sale invoice records formatted for sticker printing
CREATE OR ALTER PROCEDURE dbo.usp_GetRecentDirectSaleInvoices
    @TopCount INT = 100,
    @SearchKeyword NVARCHAR(100) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    
    SELECT TOP (@TopCount)
        InvoiceNo AS [Invoice Number],
        ItemCode AS [Item Code],
        ItemName AS [Item Name],
        Quantity AS [Quantity],
        CONVERT(VARCHAR(10), InvoiceDate, 120) AS [Invoice Date],
        ISNULL(CustomerName, 'Walk-in / Direct') AS [Customer Name],
        ISNULL(Status, 'Pending') AS [Status]
    FROM dbo.DirectSaleInvoices
    WHERE (@SearchKeyword IS NULL OR @SearchKeyword = '' 
           OR InvoiceNo LIKE '%' + @SearchKeyword + '%' 
           OR ItemCode LIKE '%' + @SearchKeyword + '%' 
           OR ItemName LIKE '%' + @SearchKeyword + '%')
    ORDER BY ID DESC;
END
GO

PRINT 'Stored procedure usp_GetRecentDirectSaleInvoices created/updated successfully.';
GO

-- 3. Verification Test
EXEC dbo.usp_GetRecentDirectSaleInvoices @TopCount = 5;
GO
