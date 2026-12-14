USE [Common]
GO

/****** Object:  View [dbo].[vw_DBA_AGReport]    Script Date: 27/11/2026 01:48:17 ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE VIEW [dbo].[vw_DBA_AGReport]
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

SELECT SERVERPROPERTY('MachineName') AS "MachineName",SERVERPROPERTY('ProductVersion') AS SQLBuildVersion,
            CS.replica_server_name,
            C.name AS [Availability Group],
            RS.role_desc,
            CASE
                              WHEN RS.synchronization_health_desc != 'HEALTHY' THEN 'NOT HEALTHY'
                              ELSE 'HEALTHY' END AS AG_health_desc,
            (
                SELECT   sqlserver_start_time FROM sys.dm_os_sys_info
            ) AS [Server_Uptime],
            (
                SELECT   CONVERT(varchar, DATEDIFF(DAY, sqlserver_start_time, GETDATE())) FROM sys.dm_os_sys_info
            ) AS [Uptime_Days],
			IIF((SELECT   CONVERT(varchar, DATEDIFF(DAY, sqlserver_start_time, GETDATE())) FROM sys.dm_os_sys_info) > 1,
                'No',
                'Yes'
            ) AS "Reboot Status"

     FROM sys.availability_groups_cluster AS C
         INNER JOIN sys.dm_hadr_availability_replica_cluster_states AS CS
             ON CS.group_id = C.group_id
         INNER JOIN sys.dm_hadr_availability_replica_states AS RS
             ON RS.replica_id = CS.replica_id
     WHERE CS.replica_server_name = @@SERVERNAME;
GO

