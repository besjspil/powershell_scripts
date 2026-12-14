param(
    # SQL Server instance to connect to (e.g. SERVER\INSTANCE)
    [Parameter(Mandatory = $true)]
    [string]$SqlInstance,

    # Database context (default = master, which is required for most server-level queries)
    [Parameter(Mandatory = $false)]
    [string]$SqlDatabase = "master",

    # Recipient(s) of the report
    [Parameter(Mandatory = $true)]
    [string[]]$MailTo,

    # SMTP port (25 = typical internal relay, 587 = authenticated SMTP)
    [Parameter(Mandatory = $false)]
    [int]$SmtpPort = 25,

    # Enable SSL if required by SMTP server
    [Parameter(Mandatory = $false)]
    [switch]$UseSsl,

    # Email subject prefix
    [Parameter(Mandatory = $false)]
    [string]$Subject = "SQL Server migration checker report"
)

# Enforce strict coding rules (catches undefined variables, etc.)
Set-StrictMode -Version Latest

# Stop execution immediately on errors (important for reliable reporting)
$ErrorActionPreference = 'Stop'

# ------------------------------------------------------------
# Converts a .NET DataTable (SQL output) into PowerShell objects
# This allows easier manipulation and HTML conversion later
# ------------------------------------------------------------
function Convert-DataTableToObjects {
    param([Parameter(Mandatory = $true)][System.Data.DataTable]$Table)

    $rows = foreach ($row in $Table.Rows) {
        $obj = [ordered]@{}

        # Loop through each column and map values
        foreach ($col in $Table.Columns) {
            $value = $row[$col.ColumnName]

            # Handle NULL values properly
            if ($null -eq $value -or $value -is [DBNull]) {
                $obj[$col.ColumnName] = $null
            }
            else {
                $obj[$col.ColumnName] = $value
            }
        }

        [pscustomobject]$obj
    }

    return @($rows)
}

# ------------------------------------------------------------
# Executes a SQL query using ADO.NET
# Uses Windows Authentication (Integrated Security)
# ------------------------------------------------------------
function Invoke-SqlQuery {
    param(
        [string]$ConnectionString,
        [string]$Query
    )

    $conn = New-Object System.Data.SqlClient.SqlConnection $ConnectionString

    try {
        $cmd = $conn.CreateCommand()
        $cmd.CommandText = $Query

        # No timeout (important for large environments)
        $cmd.CommandTimeout = 0

        $adapter = New-Object System.Data.SqlClient.SqlDataAdapter $cmd
        $dt = New-Object System.Data.DataTable

        $conn.Open()
        [void]$adapter.Fill($dt)

        return Convert-DataTableToObjects -Table $dt
    }
    finally {
        # Always clean up connection (even on failure)
        if ($conn.State -eq 'Open') { $conn.Close() }
        $conn.Dispose()
    }
}

# ------------------------------------------------------------
# Builds a formatted HTML section per query
# Handles:
#   - Normal results (table)
#   - Empty results
#   - Errors
# ------------------------------------------------------------
function New-HtmlSection {
    param(
        [string]$Title,
        [object[]]$Rows = @(),
        [string]$ErrorText = $null
    )

    # Encode values to avoid HTML rendering issues
    $safeTitle = [System.Net.WebUtility]::HtmlEncode($Title)

    # Ensure we treat null as empty array
    $rowCount = @($Rows).Count

    $section = @()
    $section += "<div class='section'>"
    $section += "<h2>$safeTitle</h2>"

    if ($ErrorText) {
        # Display query error clearly
        $safeError = [System.Net.WebUtility]::HtmlEncode($ErrorText)
        $section += "<div class='error'>Error: $safeError</div>"
    }
    elseif ($rowCount -eq 0) {
        # Explicitly show empty results
        $section += "<div class='empty'>No rows returned.</div>"
    }
    else {
        # Convert results to HTML table
        $section += ($Rows | ConvertTo-Html -Fragment | Out-String)
    }

    $section += "</div>"

    return ($section -join "`n")
}

# ------------------------------------------------------------
# Build SQL connection string (Windows Authentication)
# Uses current user context running the script
# ------------------------------------------------------------
$csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
$csb["Data Source"] = $SqlInstance
$csb["Initial Catalog"] = $SqlDatabase
$csb["Integrated Security"] = $true
$csb["Encrypt"] = $true
$csb["TrustServerCertificate"] = $true
$csb["Connect Timeout"] = 30

$connectionString = $csb.ConnectionString

# ------------------------------------------------------------
# Define all queries to run
# Each query becomes a section in the final report
# ------------------------------------------------------------
$queries = @(
 #   @{ Name="Server properties"; Sql="SELECT SERVERPROPERTY('ProductVersion') AS ProductVersion" },
 #   @{ Name="Server properties"; Sql="SELECT SERVERPROPERTY('BuildClrVersion') AS BuildClrVersion, SERVERPROPERTY('Collation') AS Collation, SERVERPROPERTY('CollationID') AS CollationID, SERVERPROPERTY('ComparisonStyle') AS ComparisonStyle, SERVERPROPERTY('Edition') AS Edition, SERVERPROPERTY('EditionID') AS EditionID, SERVERPROPERTY('EngineEdition') AS EngineEdition, SERVERPROPERTY('FilestreamConfiguredLevel') AS FilestreamConfiguredLevel, SERVERPROPERTY('FilestreamEffectiveLevel') AS FilestreamEffectiveLevel, SERVERPROPERTY('FilestreamShareName') AS FilestreamShareName, SERVERPROPERTY('HadrManagerStatus') AS HadrManagerStatus, SERVERPROPERTY('InstanceDefaultBackupPath') AS InstanceDefaultBackupPath, SERVERPROPERTY('InstanceDefaultDataPath') AS InstanceDefaultDataPath, SERVERPROPERTY('InstanceDefaultLogPath') AS InstanceDefaultLogPath, SERVERPROPERTY('InstanceName') AS InstanceName, SERVERPROPERTY('IsAdvancedAnalyticsInstalled') AS IsAdvancedAnalyticsInstalled, SERVERPROPERTY('IsBigDataCluster') AS IsBigDataCluster, SERVERPROPERTY('IsClustered') AS IsClustered, SERVERPROPERTY('IsExternalAuthenticationOnly') AS IsExternalAuthenticationOnly, SERVERPROPERTY('IsExternalGovernanceEnabled') AS IsExternalGovernanceEnabled, SERVERPROPERTY('IsFullTextInstalled') AS IsFullTextInstalled, SERVERPROPERTY('IsHadrEnabled') AS IsHadrEnabled, SERVERPROPERTY('IsIntegratedSecurityOnly') AS IsIntegratedSecurityOnly, SERVERPROPERTY('IsLocalDB') AS IsLocalDB, SERVERPROPERTY('IsPolyBaseInstalled') AS IsPolyBaseInstalled, SERVERPROPERTY('IsServerSuspendedForSnapshotBackup') AS IsServerSuspendedForSnapshotBackup, SERVERPROPERTY('IsSingleUser') AS IsSingleUser, SERVERPROPERTY('IsTempDbMetadataMemoryOptimized') AS IsTempDbMetadataMemoryOptimized, SERVERPROPERTY('IsXTPSupported') AS IsXTPSupported, SERVERPROPERTY('LCID') AS LCID, SERVERPROPERTY('LicenseType') AS LicenseType, SERVERPROPERTY('NumLicenses') AS NumLicenses, SERVERPROPERTY('PathSeparator') AS PathSeparator, SERVERPROPERTY('ProductBuild') AS ProductBuild, SERVERPROPERTY('ProductBuildType') AS ProductBuildType, SERVERPROPERTY('ProductLevel') AS ProductLevel, SERVERPROPERTY('ProductMajorVersion') AS ProductMajorVersion, SERVERPROPERTY('ProductMinorVersion') AS ProductMinorVersion, SERVERPROPERTY('ProductUpdateLevel') AS ProductUpdateLevel, SERVERPROPERTY('ProductUpdateReference') AS ProductUpdateReference, SERVERPROPERTY('ProductUpdateType') AS ProductUpdateType, SERVERPROPERTY('ProductVersion') AS ProductVersion, SERVERPROPERTY('ResourceVersion') AS ResourceVersion, SERVERPROPERTY('SqlCharSet') AS SqlCharSet, SERVERPROPERTY('SqlCharSetName') AS SqlCharSetName, SERVERPROPERTY('SqlSortOrder') AS SqlSortOrder, SERVERPROPERTY('SqlSortOrderName') AS SqlSortOrderName, SERVERPROPERTY('SuspendedDatabaseCount') AS SuspendedDatabaseCount" },
     @{ Name="Server properties"; Sql="
     SELECT 'BuildClrVersion' AS Property, CAST(SERVERPROPERTY('BuildClrVersion') AS nvarchar(256)) AS Value UNION ALL
     SELECT 'Collation', CAST(SERVERPROPERTY('Collation') AS nvarchar(256)) UNION ALL
     SELECT 'CollationID', CAST(SERVERPROPERTY('CollationID') AS nvarchar(256)) UNION ALL
     SELECT 'ComparisonStyle', CAST(SERVERPROPERTY('ComparisonStyle') AS nvarchar(256)) UNION ALL
     SELECT 'Edition', CAST(SERVERPROPERTY('Edition') AS nvarchar(256)) UNION ALL
     SELECT 'EditionID', CAST(SERVERPROPERTY('EditionID') AS nvarchar(256)) UNION ALL
     SELECT 'EngineEdition', CAST(SERVERPROPERTY('EngineEdition') AS nvarchar(256)) UNION ALL
     SELECT 'FilestreamConfiguredLevel', CAST(SERVERPROPERTY('FilestreamConfiguredLevel') AS nvarchar(256)) UNION ALL
     SELECT 'FilestreamEffectiveLevel', CAST(SERVERPROPERTY('FilestreamEffectiveLevel') AS nvarchar(256)) UNION ALL
     SELECT 'FilestreamShareName', CAST(SERVERPROPERTY('FilestreamShareName') AS nvarchar(256)) UNION ALL
     SELECT 'HadrManagerStatus', CAST(SERVERPROPERTY('HadrManagerStatus') AS nvarchar(256)) UNION ALL
     SELECT 'InstanceDefaultBackupPath', CAST(SERVERPROPERTY('InstanceDefaultBackupPath') AS nvarchar(256)) UNION ALL
     SELECT 'InstanceDefaultDataPath', CAST(SERVERPROPERTY('InstanceDefaultDataPath') AS nvarchar(256)) UNION ALL
     SELECT 'InstanceDefaultLogPath', CAST(SERVERPROPERTY('InstanceDefaultLogPath') AS nvarchar(256)) UNION ALL
     SELECT 'InstanceName', CAST(SERVERPROPERTY('InstanceName') AS nvarchar(256)) UNION ALL
     SELECT 'IsAdvancedAnalyticsInstalled', CAST(SERVERPROPERTY('IsAdvancedAnalyticsInstalled') AS nvarchar(256)) UNION ALL
     SELECT 'IsBigDataCluster', CAST(SERVERPROPERTY('IsBigDataCluster') AS nvarchar(256)) UNION ALL
     SELECT 'IsClustered', CAST(SERVERPROPERTY('IsClustered') AS nvarchar(256)) UNION ALL
     SELECT 'IsExternalAuthenticationOnly', CAST(SERVERPROPERTY('IsExternalAuthenticationOnly') AS nvarchar(256)) UNION ALL
     SELECT 'IsExternalGovernanceEnabled', CAST(SERVERPROPERTY('IsExternalGovernanceEnabled') AS nvarchar(256)) UNION ALL
     SELECT 'IsFullTextInstalled', CAST(SERVERPROPERTY('IsFullTextInstalled') AS nvarchar(256)) UNION ALL
     SELECT 'IsHadrEnabled', CAST(SERVERPROPERTY('IsHadrEnabled') AS nvarchar(256)) UNION ALL
     SELECT 'IsIntegratedSecurityOnly', CAST(SERVERPROPERTY('IsIntegratedSecurityOnly') AS nvarchar(256)) UNION ALL
     SELECT 'IsLocalDB', CAST(SERVERPROPERTY('IsLocalDB') AS nvarchar(256)) UNION ALL
     SELECT 'IsPolyBaseInstalled', CAST(SERVERPROPERTY('IsPolyBaseInstalled') AS nvarchar(256)) UNION ALL
     SELECT 'IsServerSuspendedForSnapshotBackup', CAST(SERVERPROPERTY('IsServerSuspendedForSnapshotBackup') AS nvarchar(256)) UNION ALL
     SELECT 'IsSingleUser', CAST(SERVERPROPERTY('IsSingleUser') AS nvarchar(256)) UNION ALL
     SELECT 'IsTempDbMetadataMemoryOptimized', CAST(SERVERPROPERTY('IsTempDbMetadataMemoryOptimized') AS nvarchar(256)) UNION ALL
     SELECT 'IsXTPSupported', CAST(SERVERPROPERTY('IsXTPSupported') AS nvarchar(256)) UNION ALL
     SELECT 'LCID', CAST(SERVERPROPERTY('LCID') AS nvarchar(256)) UNION ALL
     SELECT 'LicenseType', CAST(SERVERPROPERTY('LicenseType') AS nvarchar(256)) UNION ALL
     SELECT 'NumLicenses', CAST(SERVERPROPERTY('NumLicenses') AS nvarchar(256)) UNION ALL
     SELECT 'PathSeparator', CAST(SERVERPROPERTY('PathSeparator') AS nvarchar(256)) UNION ALL
     SELECT 'ProductBuild', CAST(SERVERPROPERTY('ProductBuild') AS nvarchar(256)) UNION ALL
     SELECT 'ProductBuildType', CAST(SERVERPROPERTY('ProductBuildType') AS nvarchar(256)) UNION ALL
     SELECT 'ProductLevel', CAST(SERVERPROPERTY('ProductLevel') AS nvarchar(256)) UNION ALL
     SELECT 'ProductMajorVersion', CAST(SERVERPROPERTY('ProductMajorVersion') AS nvarchar(256)) UNION ALL
     SELECT 'ProductMinorVersion', CAST(SERVERPROPERTY('ProductMinorVersion') AS nvarchar(256)) UNION ALL
     SELECT 'ProductUpdateLevel', CAST(SERVERPROPERTY('ProductUpdateLevel') AS nvarchar(256)) UNION ALL
     SELECT 'ProductUpdateReference', CAST(SERVERPROPERTY('ProductUpdateReference') AS nvarchar(256)) UNION ALL
     SELECT 'ProductUpdateType', CAST(SERVERPROPERTY('ProductUpdateType') AS nvarchar(256)) UNION ALL
     SELECT 'ProductVersion', CAST(SERVERPROPERTY('ProductVersion') AS nvarchar(256)) UNION ALL
     SELECT 'ResourceVersion', CAST(SERVERPROPERTY('ResourceVersion') AS nvarchar(256)) UNION ALL
     SELECT 'SqlCharSet', CAST(SERVERPROPERTY('SqlCharSet') AS nvarchar(256)) UNION ALL
     SELECT 'SqlCharSetName', CAST(SERVERPROPERTY('SqlCharSetName') AS nvarchar(256)) UNION ALL
     SELECT 'SqlSortOrder', CAST(SERVERPROPERTY('SqlSortOrder') AS nvarchar(256)) UNION ALL
     SELECT 'SqlSortOrderName', CAST(SERVERPROPERTY('SqlSortOrderName') AS nvarchar(256)) UNION ALL
     SELECT 'SuspendedDatabaseCount', CAST(SERVERPROPERTY('SuspendedDatabaseCount') AS nvarchar(256))
     " },
	@{ Name="Server configurations"; Sql="SELECT name,value,minimum,maximum,value_in_use FROM sys.configurations" },
    @{ Name="Trace flags"; Sql="DBCC TRACESTATUS(-1)" },
    @{ Name="Disk configs"; Sql="SELECT DISTINCT vs.volume_mount_point, vs.logical_volume_name, CONVERT(DECIMAL(18,2), vs.total_bytes / 1073741824.0) AS total_size_gb FROM sys.master_files AS mf CROSS APPLY sys.dm_os_volume_stats(mf.database_id, mf.file_id) AS vs" },
    @{ Name="TempDB file count"; Sql="SELECT COUNT(*) AS tempdb_file_count FROM tempdb.sys.database_files WHERE type_desc='ROWS'" },
    @{ Name="Server Triggers"; Sql="SELECT name, sys.fn_varbintohexstr(hashbytes('SHA2_256', OBJECT_DEFINITION(object_id))) AS trigger_text, is_disabled FROM sys.server_triggers" },
    @{ Name="Certificates"; Sql="SELECT name, pvt_key_encryption_type_desc, issuer_name, cert_serial_number, string_sid, subject FROM sys.certificates WHERE name NOT LIKE '[#][#]%' ORDER BY name" },
    @{ Name="Symmetric Keys"; Sql="SELECT name, algorithm_desc FROM sys.symmetric_keys ORDER BY name" },
    @{ Name="Logins (SID)"; Sql="SELECT name, CAST(sys.fn_varbintohexstr(sid) AS varchar(250)) AS sid FROM sys.syslogins WHERE name NOT LIKE '[#][#]%' ORDER BY name" },
    @{ Name="Databases"; Sql="SELECT name, suser_sname(owner_sid) AS Owner, compatibility_level, collation_name, snapshot_isolation_state_desc, recovery_model_desc, page_verify_option_desc, is_fulltext_enabled, is_read_committed_snapshot_on, is_cdc_enabled, is_encrypted, is_auto_update_stats_on FROM sys.databases ORDER BY name" },
	@{ Name="TDE"; Sql="SELECT d.name AS database_name, dek.encryptor_type, c.name AS cert_name, sys.fn_varbintohexstr(dek.encryptor_thumbprint) AS encryptor_thumbprint FROM sys.dm_database_encryption_keys dek LEFT JOIN sys.certificates c ON dek.encryptor_thumbprint = c.thumbprint INNER JOIN sys.databases d ON dek.database_id = d.database_id WHERE dek.encryptor_type = 'CERTIFICATE'" },
    @{ Name="Credentials"; Sql="SELECT name, credential_identity FROM sys.credentials ORDER BY name" },
    @{ Name="SQL Agent Jobs"; Sql="SELECT j.name AS job_name, s.step_id, s.step_name, s.subsystem, sys.fn_varbintohexstr(hashbytes('SHA2_256', s.command)) AS command_hash, sch.enabled AS schedule_enabled, sch.freq_type, sch.freq_interval, sch.freq_subday_type, sch.freq_subday_interval, sch.freq_relative_interval, sch.freq_recurrence_factor FROM msdb.dbo.sysjobs j LEFT JOIN msdb.dbo.sysjobsteps s ON j.job_id = s.job_id LEFT JOIN msdb.dbo.sysjobschedules js ON j.job_id = js.job_id LEFT JOIN msdb.dbo.sysschedules sch ON js.schedule_id = sch.schedule_id WHERE j.name NOT IN ('AlwaysOn_Latency_Data_Collection') AND j.name NOT LIKE '%-%-%-%-%' ORDER BY j.name, s.step_id" },
    @{ Name="Linked Servers"; Sql="SELECT s.name, l.remote_name, s.product, s.provider, s.data_source, s.location, s.provider_string, s.catalog, s.connect_timeout, s.query_timeout, s.is_linked, s.is_remote_login_enabled, s.is_rpc_out_enabled, s.is_data_access_enabled, s.is_collation_compatible, s.uses_remote_collation, s.collation_name, s.lazy_schema_validation, s.is_system, s.is_publisher, s.is_subscriber, s.is_distributor, s.is_nonsql_subscriber, s.is_remote_proc_transaction_promotion_enabled, s.is_rda_server FROM sys.servers s LEFT JOIN sys.linked_logins l ON s.server_id = l.server_id WHERE s.is_linked = 1" }
)

# ------------------------------------------------------------
# Execute all queries and capture results
# Each query is isolated so one failure doesn’t stop the report
# ------------------------------------------------------------
$results = @()

foreach ($q in $queries) {
    try {
        $rows = Invoke-SqlQuery -ConnectionString $connectionString -Query $q.Sql

        $results += [pscustomobject]@{
            Section = $q.Name
            Rows    = @($rows).Count
            Data    = @($rows)
            Error   = $null
        }
    }
    catch {
        # Capture error instead of failing entire script
        $results += [pscustomobject]@{
            Section = $q.Name
            Rows    = 0
            Data    = @()
            Error   = $_.Exception.Message
        }
    }
}

# ------------------------------------------------------------
# HTML styling for email report
# ------------------------------------------------------------
$style = @"
<style>
body { font-family: Segoe UI; font-size: 12px; }
table { border-collapse: collapse; width: 100%; }
th, td { border: 1px solid #ccc; padding: 5px; }
th { background: #eee; }
.error { color: red; }
</style>
"@

# Build each section of the report
$sections = foreach ($r in $results) {
    New-HtmlSection -Title $r.Section -Rows $r.Data -ErrorText $r.Error
}

# Combine into full HTML body
$body = @"
<html>
<head>$style</head>
<body>
<h2>SQL migration checker Report - $SqlInstance</h2>
$($sections -join "`n")
</body>
</html>
"@

# ------------------------------------------------------------
# Hardcoded email settings (internal relay)
# ------------------------------------------------------------
$SmtpServer = "smtp-internal.cmc.local"
$MailFrom   = "dbas@cmcmarkets.com"

# ------------------------------------------------------------
# Send email
# ------------------------------------------------------------
$mailParams = @{
    From       = $MailFrom
    To         = $MailTo -join ','
    Subject    = "$Subject - $SqlInstance"
    Body       = $body
    BodyAsHtml = $true
    SmtpServer = $SmtpServer
    Port       = $SmtpPort
}

if ($UseSsl) { $mailParams.UseSsl = $true }

Send-MailMessage @mailParams

Write-Host "Report sent successfully."