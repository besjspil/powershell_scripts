Purpose
The CMC SQL Health Report collects information from the configured SQL Server and its availability-group replicas, then sends an HTML email to the configured recipient.

How to run
Open Windows PowerShell on a machine that can reach the SQL Server replicas and the internal SMTP server. Use a Windows account with the permissions needed to query the instances, availability-group metadata, SQL Agent history, msdb backup history, and the custom reporting objects.

Make sure the SqlServer PowerShell module is installed and provides Invoke-Sqlcmd with the TrustServerCertificate parameter.

Run the current script: C:\Release_Scripts\CMC-UKSQLHealthReport.ps1

Confirm the production prompt and review the resulting email at j.spillett@cmcmarkets.com. The script uses the current Windows username to form the sender address and sends through smtp-internal.cmc.local.

The path above is specific to James's machine and current workspace. If the script is moved, run it from its new location. The configured target is PSVUK3WSQM401\P04SQMSQL; the script also connects to discovered replicas.


What the report checks
Availability-group health: replica name, role, health, SQL build version and server uptime, using the custom AG reporting view.

SQL Agent jobs failed in the last seven days: failed job outcome records, with the failure time and message, grouped by replica. Results depend on retained SQL Agent history.

Job and schedule status: each replica's jobs, enabled status, schedule and frequency, plus the last successful run for enabled jobs. Jobs without a schedule are labelled accordingly. Last-run results depend on retained history.

Recent database backups: most recent full and log backup timestamps and their age for all databases except tempdb. This is informational, with no pass/fail thresholds. It uses backup history on the configured target instance; backups performed on another replica may not appear.

SQL Server errors: errors returned by the custom reporting procedure for the previous 24 hours on each replica.

Different replica build versions are shown in the availability-group table; a difference alone does not establish that either build is unsupported.


How it works
The script reads its server, error lookback, recipient and SMTP settings. Because the target name begins with P, it displays a production confirmation popup.

It queries availability-group metadata to find replicas, then queries common.dbo.vw_DBA_AGReport on each replica.

It reads SQL Agent job, schedule and history tables in msdb on each replica. It queries the configured instance's sys.databases and msdb.dbo.backupset for backup information.

It calls common.dbo.usp_DBA_SQLErrorReport on each replica with a 24-hour lookback.

It converts the results into HTML tables and sends the email using Send-MailMessage.

The script's own SQL queries are read-only and it does not enable, disable or run SQL Agent jobs. The definitions of the two custom common objects have not been reviewed, so their indirect dependencies and effects should be checked separately.


Connection and troubleshooting
The script currently uses -TrustServerCertificate on SQL connections, bypassing certificate validation. Use it only where the server and replica identities have been independently verified. A trusted SQL Server certificate is the preferred permanent fix.

If a report cannot collect a replica's job or schedule history, the relevant section displays an error. Check connectivity, SQL permissions and availability of the required objects.

Blank backup values mean no matching backup was found in the queried instance's retained history; they do not prove a backup has never occurred.

The script depends directly on common.dbo.vw_DBA_AGReport and common.dbo.usp_DBA_SQLErrorReport; check that they are available on the replicas and inspect their definitions for further dependencies.
