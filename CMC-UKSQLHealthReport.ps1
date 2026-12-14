<#
Import-module dbatools


    .SYNOPSIS
        The PowerShell script performs SQL Server Health Check on below items and generates an email report highlighting any potential issues
		found during the assessment.
		a. Server Availability Group Health
		b. SQL Server Errors
		d. SQL Failed Jobs
		e. Backup Report
		f. SQL Build Version
 

    .PREREQUISITES
        1. The script should be executed on a machine that has Powershell ISE or VSCODE
		2. The SQL Server Powershell module must be installed.
		3. The script must be run with an adm- account that has sufficient privileges to query and access the SQL Server being assessed.
        
    .LINK
        Jira ticket associated with origional requirements of this script
        
		
    .EXAMPLE
        To execute the file use below command
         .\SQLPatchingReport.ps1

    .RELEASENOTES
        Date        	Author                      Description
        ----------- 	--------------------------- ---------------------------------------------------------------------------
        20/July/2023  	Sangram Singh               ITSM-571472
#>

<########## Start Declare Variable ######################################>
# Define the SQL servers to Check
$Sqlservers = @(
    'PSVUK3WSQM401\P04SQMSQL'
)

# Define SQL Parameter
# This variable defines the number of SQL errors that have occurred in the last hour(s).
$ErrorLog = 24


# Define email parameters
# This variable defines the email address that will receive the report.
$ToEmail = 'j.spillett@cmcmarkets.com'

# This variable defines the SMTP server that will be used to send the email.
$SmtpServer = "smtp-internal.cmc.local"

# This variable defines the subject line of the email report.
$EmailSubject = 'SQL Health Report'

<######### End Declare Variable #######################################>
<######### DON'T CHANGE ANYTHING BELOW THIS LINE #########>


# region start a timer
$elapsed = [System.Diagnostics.Stopwatch]::StartNew()

if ([bool]($Sqlservers.toUpper() -match '^P')) {
    write-host "This script will be run against Production server(s). Confirm Prompt" -ForegroundColor Red
    $prompt = "This script will be run against the following servers:`n$($Sqlservers.toUpper() -join "`n")`nDo you want to continue?"
    $choice = (New-Object -ComObject Wscript.Shell).Popup($prompt,0,"THIS IS TARGETING PRODUCTION!! Are you sure you want to proceed?",0x30 + 0x4)
    # Input 7 is No | Input 6 is Yes
    if ($choice -eq 7) {
        Return
    }
}

# Get the local hostname without the domain name
#$HostName = $env:COMPUTERNAME

# Get the current username without the domain name
$UserName = $env:USERNAME
if ($UserName.Contains("\") -or $UserName.Contains("@")) {
    $UserName = $UserName.Split("\")[-1].Split("@")[0]
}

# Combine username to form the email address
$FromEmail = "$UserName@cmcmarkets.com"

$PreContent = @"
<table class="report-header" width="100%" cellspacing="0" cellpadding="0"><tr><td>CMC Markets &nbsp; | &nbsp; SQL Server Health Report</td></tr></table>
<p>Please review the health checks below for <strong>$Sqlservers</strong>.</p>
"@

$PostContent = @"
<p>Regards,<br>dbas@cmcmarkets.com</p>
<table class="report-footer" width="100%" cellspacing="0" cellpadding="0"><tr><td>Generated $(Get-Date -Format 'dd/MM/yyyy HH:mm')</td></tr></table>
"@

$Header = @"
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<style>
body { font-family: Lato, Helvetica, Arial, sans-serif; color: #1b2429; font-size: 13px; line-height: 1.5; }
h2 { color: #071633; font-size: 20px; font-weight: bold; margin: 32px 0 12px; padding-bottom: 8px; border-bottom: 2px solid #00c5e8; }
h3 { color: #071633; font-size: 15px; font-weight: bold; margin: 20px 0 8px; }
table { border-collapse: collapse; margin-bottom: 22px; }
th { background: #071633; color: #ffffff; text-align: left; font-weight: normal; padding: 10px; }
td { padding: 8px 10px; border-bottom: 1px solid #e8e9ed; vertical-align: top; }
.report-header td, .report-footer td { background: #071633; color: #ffffff; border: 0; padding: 12px; }
.report-header td { font-size: 21px; }
</style>
"@

# Remove status colours while retaining the descriptive status text.
function Format-ReportStatus {
    param([string]$Html)
    $Html = [regex]::Replace($Html, '(?i)background-color\s*:\s*[^;''"}]+;?', '')
    $Html = [regex]::Replace($Html, '(?i)\bcolor\s*:\s*#[0-9a-f]{6}\s*;?', '')
    $Html = $Html.Replace('<h2>', '<h2 style="font-family:Arial,sans-serif;font-size:20px;font-weight:bold;color:#071633;margin:32px 0 12px;padding-bottom:8px;border-bottom:2px solid #00c5e8;">')
    $Html = $Html.Replace('<h3>', '<h3 style="font-family:Arial,sans-serif;font-size:15px;font-weight:bold;color:#071633;margin:20px 0 8px;">')
    return $Html
}

<# This function returns the SWS environment name for the specified server.#>
function Get-SWSEnvName {
    Param(
        [string]$Server
    )
    if ($Server -eq "localhost") {
        $Server = $env:computername
    }
    [string]$EnvCharacter = $Server.SubString(0, 3)
    switch -wildcard ($EnvCharacter) {
        "SSV" { $SWSEnvironmentName = 'Sandpit' }
        "HSV" { $SWSEnvironmentName = 'DEV' }
        "NSV" { $SWSEnvironmentName = 'NFR' }
        "PSV" { $SWSEnvironmentName = 'PROD' }
        "RSV" { $SWSEnvironmentName = 'PREPROD' }
        "QSV" { $SWSEnvironmentName = 'UAT' }
        "SQM" { $SWSEnvironmentName = 'SQM' }
        "EW8" { $SWSEnvironmentName = 'EW8' }
        "AAW" { $SWSEnvironmentName = 'AAW' }
        "TSV" { $SWSEnvironmentName = 'TEST' }
        default { $SWSEnvironmentName = '_UNKNOWN' }
    }
    return $SWSEnvironmentName 
}

# Loop through each SQL server
$AGQueryOut, $AGQuery, $replicaname, $AG, $results, $AGSummary = $null
if ( $null -ne $Sqlservers ) {
    foreach ( $sqlserver in $Sqlservers ) {
        write-host "########## $sqlserver #############" -ForegroundColor Blue
        try {


        
            $AGQuery = "
            SELECT CS.replica_server_name, RS.role_desc
            FROM sys.availability_groups_cluster AS C
            INNER JOIN sys.dm_hadr_availability_replica_cluster_states AS CS
                ON CS.group_id = C.group_id
            INNER JOIN sys.dm_hadr_availability_replica_states AS RS
                ON RS.replica_id = CS.replica_id;"
            
        
            $AGQueryOut = Invoke-Sqlcmd -ServerInstance $SQLServer -Database master -Query $AGQuery  -ErrorAction Stop -TrustServerCertificate  ; 

            $replicaname = $AGQueryOut.replica_server_name
            Write-Host "Collecting available SQL replicas...done!" -ForegroundColor Green

            # reset array
       
            $results = @(); $VersionSummary = @();
            foreach ( $server in $replicaname ) {
                $AG = "SELECT * FROM common.dbo.vw_DBA_AGReport;"
                $execute = Invoke-SqlCmd -ServerInstance $server -Database common -Query $AG  -AbortOnError -OutputSqlErrors $true -Verbose -TrustServerCertificate ;
                $results += $execute
            }
            #$results | format-table 

            # Create an HTML table
            $VersionSummary = @"
        <table style='width: 25%'>
        <tr>
        <caption style='font-weight: bold; font-size: 18px;'><br>Availability Group(s) Health Summary<br></caption>
        </tr>
         <th>Replica_server_name</th>
         <th>SQLBuildVersion</th>
         <th>Availability Group</th>
         <th>Role_desc</th>
         <th>AG_health_desc</th>
         <th>Server_Uptime</th>
         <th>Uptime_Days</th>
         </tr>
"@
        
            foreach ($row in $results) {
                $cellStyle = "style='background-color: #00ff00'"
                if (($results.SQLBuildVersion | Get-Unique).count -gt 1) { 
                    $cellStyle = "style='background-color: yellow'"
                    $SQLBuildVersionStatus = 'Fail' ; 
                }
                else {
                    $SQLBuildVersionStatus = 'Pass'
                }         
                $VersionSummary += @"
            <tr>
                <td>$($row.replica_server_name)</td>
                <td $cellStyle>$($row.SQLBuildVersion)</td>
                <td>$($row.'Availability Group')</td>
                <td>$($row.role_desc)</td>
                <td>$($row.AG_health_desc)</td>
                <td>$($row.Server_Uptime)</td>
                <td>$($row.Uptime_Days)</td>
            </tr>
"@
            } 

            if (($results | Where-Object { $_.AG_health_desc -eq 'NOT HEALTHY' }).Count -eq 0) {
                $vAGHealth = 'Pass'
                $AGSummary_temp = $results | select-object replica_server_name , SQLBuildVersion, 'Availability Group', role_desc, AG_health_desc, Server_Uptime, Uptime_Days | ConvertTo-HTML -Fragment -PreContent "<h2>Availability Group(s) Health Summary</h2>" | `
                    ForEach-Object { $PSItem -replace "<td>PRIMARY</td>", "<td style='background-color:#00ff00'>PRIMARY</td>" }
                
                $AGSummary = $AGSummary_temp | ForEach-Object { $PSItem -replace "<td>HEALTHY</td>", "<td style='background-color:#00ff00'>HEALTHY</td>" }
                $AGSummary += "<br>"  # Add new line after the HTML table

            }
            else {
                $vAGHealth = 'Fail'
                $AGSummary_temp = $results  | select-object replica_server_name , SQLBuildVersion, 'Availability Group', role_desc, AG_health_desc, Server_Uptime, Uptime_Days | ConvertTo-HTML -Fragment -PreContent "<h2>Availability Group(s) Health Summary</h2>" | `
                    ForEach-Object { $PSItem -replace "<td>PRIMARY</td>", "<td style='background-color:#FF3D3D'>PRIMARY</td>" }
                $AGSummary = $AGSummary_temp | ForEach-Object { $PSItem -replace "<td>NOT HEALTHY</td>", "<td style='background-color:#FF3D3D'>NOT HEALTHY</td>" }
                $AGSummary += "<br>"  # Add new line after the HTML table
            }

            Write-Host "Preparing AG replicas Health Report...done!" -ForegroundColor Green

            $env = @()
            $primary = ($AGQueryOut | Where-Object { $_.role_desc -eq 'PRIMARY' }).replica_server_name
            $env = Get-SWSEnvName ($AGQueryOut | Where-Object { $_.role_desc -eq 'PRIMARY' }).replica_server_name



        
            # Read-only SQL Agent job and schedule inventory on each replica.
            $jobScheduleQuery = @"
WITH LastSuccessfulRun AS (
    SELECT job_id, MAX(msdb.dbo.agent_datetime(run_date, run_time)) AS last_successful_run
    FROM msdb.dbo.sysjobhistory
    WHERE step_id = 0 AND run_status = 1
    GROUP BY job_id
)
SELECT j.name AS job_name,
       CASE j.enabled WHEN 1 THEN 'Enabled' ELSE 'Disabled' END AS job_status,
       lsr.last_successful_run,
       s.name AS schedule_name,
       CASE s.enabled WHEN 1 THEN 'Enabled' ELSE 'Disabled' END AS schedule_status,
       CASE s.freq_type
           WHEN 1 THEN 'Once'
           WHEN 4 THEN 'Daily'
           WHEN 8 THEN 'Weekly'
           WHEN 16 THEN 'Monthly'
           WHEN 32 THEN 'Monthly, relative'
           WHEN 64 THEN 'When SQL Server Agent starts'
           WHEN 128 THEN 'When the computer is idle'
           ELSE 'Other'
       END AS schedule_frequency
FROM msdb.dbo.sysjobs AS j
LEFT JOIN LastSuccessfulRun AS lsr ON lsr.job_id = j.job_id
LEFT JOIN msdb.dbo.sysjobschedules AS js ON js.job_id = j.job_id
LEFT JOIN msdb.dbo.sysschedules AS s ON s.schedule_id = js.schedule_id
ORDER BY j.enabled, j.name, s.name;
"@
            $jobScheduleResults = @()
            foreach ($replica in @($replicaname | Select-Object -Unique)) {
                try {
                    $scheduleRows = @(Invoke-Sqlcmd -ServerInstance $replica -Database msdb -Query $jobScheduleQuery -ErrorAction Stop -TrustServerCertificate)
                    foreach ($scheduleRow in $scheduleRows) {
                        $hasSchedule = -not [string]::IsNullOrWhiteSpace([string]$scheduleRow.schedule_name)
                        $jobScheduleResults += [PSCustomObject]@{
                            'Server' = $replica
                            'Job' = $scheduleRow.job_name
                            'Job status' = $scheduleRow.job_status
                            'Last successful run' = if ($scheduleRow.job_status -ne 'Enabled') { 'Not applicable' } elseif ($null -eq $scheduleRow.last_successful_run -or $scheduleRow.last_successful_run -is [DBNull]) { 'No successful run in retained history' } else { $scheduleRow.last_successful_run }
                            'Schedule' = if ($hasSchedule) { $scheduleRow.schedule_name } else { 'No schedule' }
                            'Schedule status' = if ($hasSchedule) { $scheduleRow.schedule_status } else { 'Not applicable' }
                            'Frequency' = if ($hasSchedule) { $scheduleRow.schedule_frequency } else { 'Not applicable' }
                        }
                    }
                    if ($scheduleRows.Count -eq 0) {
                        $jobScheduleResults += [PSCustomObject]@{ 'Server' = $replica; 'Job' = 'No jobs returned'; 'Job status' = ''; 'Last successful run' = ''; 'Schedule' = ''; 'Schedule status' = ''; 'Frequency' = '' }
                    }
                }
                catch {
                    $jobScheduleResults += [PSCustomObject]@{ 'Server' = $replica; 'Job' = 'Unable to collect job schedules'; 'Job status' = 'Error'; 'Last successful run' = ''; 'Schedule' = $_.Exception.Message; 'Schedule status' = ''; 'Frequency' = '' }
                }
            }
            $jobScheduleHtml = '<h2>SQL Agent Job and Schedule Status</h2>'
            foreach ($replicaGroup in ($jobScheduleResults | Group-Object -Property Server)) {
                $replicaTitle = [System.Net.WebUtility]::HtmlEncode($replicaGroup.Name)
                $jobScheduleHtml += $replicaGroup.Group |
                    Sort-Object -Property 'Job status', 'Job', 'Schedule' |
                    Select-Object 'Job', 'Job status', 'Last successful run', 'Schedule', 'Schedule status', 'Frequency' |
                    ConvertTo-Html -Fragment -PreContent "<h3>$replicaTitle</h3>"
            }
            # Report failed job outcomes from retained SQL Agent history.
            $failedSevenDaysQuery = @"
SELECT j.name AS JobName,
       msdb.dbo.agent_datetime(h.run_date, h.run_time) AS FailedAt,
       h.message AS OutcomeMessage
FROM msdb.dbo.sysjobhistory AS h
JOIN msdb.dbo.sysjobs AS j ON j.job_id = h.job_id
WHERE h.step_id = 0 AND h.run_status = 0
  AND msdb.dbo.agent_datetime(h.run_date, h.run_time) >= DATEADD(day, -7, GETDATE())
ORDER BY FailedAt DESC, j.name;
"@
            $failedSevenDaysHtml = '<h2>SQL Agent Jobs Failed in the Last 7 Days</h2><p>Based on retained SQL Agent job history.</p>'
            foreach ($replica in @($replicaname | Select-Object -Unique)) {
                $replicaTitle = [System.Net.WebUtility]::HtmlEncode($replica)
                try {
                    $failedSevenDays = @(Invoke-Sqlcmd -ServerInstance $replica -Database msdb -Query $failedSevenDaysQuery -ErrorAction Stop -TrustServerCertificate)
                    if ($failedSevenDays.Count -gt 0) {
                        $failedSevenDaysHtml += $failedSevenDays | Select-Object JobName, FailedAt, OutcomeMessage | ConvertTo-Html -Fragment -PreContent "<h3>$replicaTitle</h3>"
                    }
                    else {
                        $failedSevenDaysHtml += "<h3>$replicaTitle</h3><p>No failed job outcomes found in retained history.</p>"
                    }
                }
                catch {
                    $errorText = [System.Net.WebUtility]::HtmlEncode($_.Exception.Message)
                    $failedSevenDaysHtml += "<h3>$replicaTitle</h3><p>Unable to collect failed job history: $errorText</p>"
                }
            }
            $SQLError = "exec common.dbo.usp_DBA_SQLErrorReport @Lasthours = $ErrorLog";

            $bkpQuery = @"
SELECT d.name AS DatabaseName,
       d.recovery_model_desc AS RecoveryModel,
       MAX(CASE WHEN b.type = 'D' THEN b.backup_finish_date END) AS LastFullBackup,
       MAX(CASE WHEN b.type = 'L' THEN b.backup_finish_date END) AS LastLogBackup,
       DATEDIFF(hour, MAX(CASE WHEN b.type = 'D' THEN b.backup_finish_date END), GETDATE()) AS HoursSinceFullBackup,
       DATEDIFF(minute, MAX(CASE WHEN b.type = 'L' THEN b.backup_finish_date END), GETDATE()) AS MinutesSinceLogBackup
FROM sys.databases d
LEFT JOIN msdb.dbo.backupset b ON d.name = b.database_name
WHERE d.name != 'tempdb'
GROUP BY d.name, d.recovery_model_desc
ORDER BY d.name;
"@
        
            $ErrorHTML = "<h2>Distinct SQL Server Errors Reported in the Last $ErrorLog Hours</h2>"
            $ErrorCount = 0
            $errorCollectionFailed = $false
            foreach ($replica in @($replicaname | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
                $replicaTitle = [System.Net.WebUtility]::HtmlEncode($replica)
                Write-Host "Collecting SQL errors on $replica" -ForegroundColor Green
                try {
                    $replicaErrors = @(Invoke-Sqlcmd -ServerInstance $replica -Database master -Query $SQLError -ErrorAction Stop -TrustServerCertificate)
                    $ErrorCount += $replicaErrors.Count
                    if ($replicaErrors.Count -gt 0) {
                        $ErrorHTML += $replicaErrors | Select-Object Server, LogDate, Message |
                            ConvertTo-Html -Fragment -PreContent "<h3>$replicaTitle - $($replicaErrors.Count) error(s)</h3>"
                    }
                    else {
                        $ErrorHTML += "<h3>$replicaTitle - 0 errors</h3><p>No errors found.</p>"
                    }
                }
                catch {
                    $errorCollectionFailed = $true
                    $errorText = [System.Net.WebUtility]::HtmlEncode($_.Exception.Message)
                    $ErrorHTML += "<h3>$replicaTitle</h3><p>Unable to collect SQL Server errors: $errorText</p>"
                }
            }
            $vsqlerrors = if ($errorCollectionFailed -or $ErrorCount -gt 0) { 'Fail' } else { 'Pass' }
            Write-Host "Preparing SQL Error Report...done!" -ForegroundColor Green
            $Backupstatus = 'N/A - informational'
            $BKPHealth = '<h2>Recent Database Backup Report</h2><p>All databases except tempdb. Each table shows that instance&#39;s retained backup history; blank values indicate no matching backup in that history.</p>'
            foreach ($replica in @($replicaname | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
                $replicaTitle = [System.Net.WebUtility]::HtmlEncode($replica)
                Write-Host "Collecting backup history on $replica" -ForegroundColor Green
                try {
                    $bkpreport = @(Invoke-Sqlcmd -ServerInstance $replica -Database master -Query $bkpQuery -ErrorAction Stop -TrustServerCertificate)
                    if ($bkpreport.Count -gt 0) {
                        $BKPHealth += $bkpreport | Select-Object DatabaseName, RecoveryModel, LastFullBackup, LastLogBackup, HoursSinceFullBackup, MinutesSinceLogBackup |
                            ConvertTo-Html -Fragment -PreContent "<h3>$replicaTitle</h3>"
                    }
                    else {
                        $BKPHealth += "<h3>$replicaTitle</h3><p>No databases returned.</p>"
                    }
                }
                catch {
                    $errorText = [System.Net.WebUtility]::HtmlEncode($_.Exception.Message)
                    $BKPHealth += "<h3>$replicaTitle</h3><p>Unable to collect backup history: $errorText</p>"
                }
            }
            Write-Host "Preparing Backup Report...done!" -ForegroundColor Green
            $Subject = @()
            switch -Regex ($primary) {
                'gbw' { $EnvLabel = $env + "_GBW_SQL" }
                'aww' { $EnvLabel = $env + "_AWW_SQL" }
                'aws' { $EnvLabel = $env + "_AWS_SQL" }
                'aaw' { $EnvLabel = $env + "_AAW_SQL" }
                'oct' { $EnvLabel = $env + "_OCT_SQL" }
                'ew8' { $EnvLabel = $env + "_EW8_SQL" }
                'sqm' { $EnvLabel = $env + "_SQM_SQL" }
                default { $EnvLabel = $env + "_UNKNOWN" } 
            }
            # Build Dashboard Summary Report
        
            $failCounter = 0
            $passCounter = 0
            $NACounter = 0
            
            $AGHealthColor = if ($vAGHealth -eq 'Fail') { $failCounter++ ; '#FF8080' } else { $passCounter++ ; '#00ff00' }
            $sqlerrorsColor = if ($vsqlerrors -eq 'Fail') { $failCounter++ ; '#FF8080' } else { $passCounter++ ; '#00ff00' }

            $vbackReportColor = '#ffffff'; $NACounter++
            $SQLBuildVersionColor = if ($SQLBuildVersionStatus -eq 'Fail') { $failCounter++ ; '#FFFF00' } else { $passCounter++ ; '#00ff00' }
                        
            $subject = $EnvLabel + ' : ' + $EmailSubject
            $subject
       
            $reportContent = Format-ReportStatus "$AGSummary $failedSevenDaysHtml $jobScheduleHtml $BKPHealth $ErrorHTML"
            $Body = ConvertTo-HTML -Body "$PreContent $reportContent $PostContent" -Head $Header

            $emailParamaters = @{
                From       = $fromEmail
                To         = $ToEmail
                Subject    = $Subject
                Body       = "$Body"
                SmtpServer = $SmtpServer
                Priority   = "High"
                BodyAsHtml = $true
            }      
    
            Send-MailMessage @emailParamaters -Verbose -WarningAction 'SilentlyContinue'
            Write-host 'Mail Send!'
        } ## End Try
        catch {
            Write-Host "Failed to Run Report on $sqlserver due to Error: $($_.Exception.Message)"
            continue  # Skip to the next iteration
        }
        write-host "Please review the email send to $ToEmail" -ForegroundColor Blue 
        #"Report generation took Duration (hh:mm:ss): {0}" -f $($elapsed.Elapsed.ToString())
    } # End Loop SQL servers
    
    $elapsed.Stop()  
    #region stop a timer
    $totalDurationFormatted = '{0:hh\:mm\:ss}' -f $elapsed.Elapsed
    write-host "Total Report Duration (hh:mm:ss): $totalDurationFormatted" -ForegroundColor Green

} # End SQL Servers
else 
{ write-host 'Please assign value(s) to variable $Sqlservers ' -ForegroundColor red }

