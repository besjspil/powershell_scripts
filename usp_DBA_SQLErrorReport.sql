USE [Common]
GO

/****** Object:  StoredProcedure [dbo].[usp_DBA_SQLErrorReport]    Script Date: 27/11/2026 01:52:24 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

Create PROCEDURE [dbo].[usp_DBA_SQLErrorReport] @Lasthours int
AS
/* 
	Function:	Used by the Powershell Script to check Database Health
	Update History
	------------------------------
	Date		Author			Change
	--------------------------------------------------------------------------------------------------------------------------------------
	17-07-2023	Sangram Singh	https://cmcmarkets.atlassian.net/browse/ITSM-571472
	--------------------------------------------------------------------------------------------------------------------------------------
*/
DECLARE @sqlStatement1 VARCHAR(200)
SET @sqlStatement1 = 'master.dbo.xp_readerrorlog'
BEGIN      
CREATE TABLE #Errors_t2 (LogDate DATETIME,ProcessInfo NVARCHAR(50),vchMessage VARCHAR(2000))
INSERT #Errors_t2 EXEC @sqlStatement1
SELECT DISTINCT @@servername AS Server , Max(LogDate) as LogDate, RTRIM(LTRIM(vchMessage)) AS Message FROM #Errors_t2 WHERE
([vchMessage] like '%error%'
or [vchMessage] like '%warn%'
or [vchMessage] like '%kill%'
or [vchMessage] like '%dead%'
or [vchMessage] like '%cannot%'
or [vchMessage] like '%could%'
or [vchMessage] like '%fail%'
or [vchMessage] like '% not %'
or [vchMessage] like '%stop%'
or [vchMessage] like '%terminate%'
or [vchMessage] like '%bypass%'
or [vchMessage] like '%roll%'
or [vchMessage] like '%truncate%'
or [vchMessage] like '%upgrade%'
or [vchMessage] like '%victim%'
or [vchMessage] like '%recover%'
or [vchMessage] like '%I/O requests taking longer than%'
or [vchMessage] like '%Timeout%' )
AND [vchMessage] not like '%errorlog%'
AND [vchMessage] not like '%No user action is required%'
AND [vchMessage] not like '%dbcc%'
AND [vchMessage] not like '%Service Broker%'
AND [vchMessage] not like '%Login failed%'
AND [vchMessage] not like '%Error: 18456%'
AND DATEDIFF(hh, LogDate, GETDATE()) <= @Lasthours
GROUP BY vchMessage
DROP TABLE #Errors_t2
END;
GO

