-- SQL Server Instance:  smg-sql01
IF (@@SERVERNAME <> 'smg-sql01')
BEGIN
PRINT 'Invalid SQL Server Connection'
RETURN
END

-----------------------------------------------------------------------------------------------
-- STEP 001 of 001
-- Delete Dr. Glover id #1713 Date:  9/1/2025
SELECT COUNT(*)
FROM [CommitteePayroll].[dbo].[TimeInputs]
WHERE [id] = 1713;
-- 1 record 

-- BEGIN TRAN

DELETE [CommitteePayroll].[dbo].[TimeInputs]
WHERE [id] = 1713;

-- COMMIT TRAN
-- ROLLBACK TRAN
-----------------------------------------------------------------------------------------------
