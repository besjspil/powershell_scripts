#requires -modules SQLServer

########################################################################
########################################################################
# Author: Konrad Katterbauer
# Report-Design: Sebastian Hebenstreit
# Version: 1.2 / 08.08.2019
########################################################################
########################################################################

Param(
[Parameter(Position=0,Mandatory=$true,HelpMessage="Please enter the instanceName. If the instanceName like *MSSQLSERVER*, please enter the servername only.")]
[string] $ServerInstance,
[string] $SQLUser,
[string] $SQLPwd,
[switch] $TrustServerCertificate,
[string] $To = "J.Spillett@cmcmarkets.com",
[string] $From = "dbas@cmcmarkets.com"
)

$ScriptName =[System.IO.Path]::GetFileNameWithoutExtension($MyInvocation.MyCommand.Name)
$ScriptPath = Split-Path $MyInvocation.MyCommand.Path

### Transcript
$Logdate = get-date -format "yyyy-MM-dd_HHmmss"
$Logpath = $ScriptPath + "\" + $ScriptName + "_$Logdate.txt"
$Today = get-date -format "yyyy-MM-dd"
Start-Transcript -path $Logpath -noclobber

########################
# Replace MSSQLSERVER Default InstanceName
########################

if($ServerInstance -like "*MSSQLSERVER*")
{
	Write-Warning "Replacing InstanceName MSSQLSERVER ..."
	$ServerInstance = $ServerInstance.Replace("\MSSQLSERVER","")
}


function ValidateEmailAddress
{
	Param([string]$address)
	try
	{
		$Mailaddress = New-Object System.Net.Mail.MailAddress($address)
		return $true
	}
	catch
	{
		return $false
	}
}

function Send-EmailStatusReportFailover{
	Param(
	[string]$HTMLText
	)
	#########################
	#########################
	#$HTMLText | out-file "d:\temp\htmloutput.html"
	
	Send-MailMessage -SmtpServer $SMTPServer -to $To -from $From -subject $Subject -body $HTMLText -Encoding UTF8 -BodyAsHtml -attachment $attachments
}

<#############################################################################################>
<# #> $email_template_version = '1.7'                                                     <# #>
<# #  Date: 08.08.2019                                                                     # #>
<# #                                                                                       # #>
<# #  CMC MARKETS INTERNAL EMAIL REPORT TEMPLATE                                           # #>
<# #  ------------------------------------------                                           # #>
<# #  Please report any fixes within the following lines of code to Sebastian Hebenstreit, # #>
<# #  in order that they can be syncronized back to all other email reports.               # #>
<#############################################################################################>
$time_start = Get-Date #set start time
#creating email attachments if necessary (images within the email header [logo and round corner])
$temp_path = "$env:localappdata\temp"
if((![System.IO.File]::Exists("$temp_path\cmc_email_report_logo.jpg")) -or (![System.IO.File]::Exists("$temp_path\cmc_email_report_round_header.jpg"))) {
    $logo = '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'
    $round_header = '/9j/4AAQSkZJRgABAQEAYABgAAD/2wBDAAYEBQYFBAYGBQYHBwYIChAKCgkJChQODwwQFxQYGBcUFhYaHSUfGhsjHBYWICwgIyYnKSopGR8tMC0oMCUoKSj/2wBDAQcHBwoIChMKChMoGhYaKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCj/wgARCABIAEgDASIAAhEBAxEB/8QAGwABAAMAAwEAAAAAAAAAAAAAAAUGBwECCAP/xAAYAQEBAQEBAAAAAAAAAAAAAAAAAwIBBP/aAAwDAQACEAMQAAABzcemIAAHdIM6jBrIAAF1XVCmKi8wAE5Ebxns85Qr5jHpiA+svsOex9vIUB3zNIHolYrqR3ceTOgAP//EACAQAAEEAgIDAQAAAAAAAAAAAAECAwQFBiAAMBARExT/2gAIAQEAAQUC6ED2vorW/rYdGJsfSz6MWifnrt6eCZ80AAbNoU65TV6a+Ls2hTrlFUCAnaurJM9VXVsV6PISo8agS3eRscmuchY9EjkAAaf/xAAWEQEBAQAAAAAAAAAAAAAAAAABIBH/2gAIAQMBAT8BgNkgNgNjI//EABkRAAMBAQEAAAAAAAAAAAAAAAECESAAEP/aAAgBAgEBPwHDNMuacM0wzTib4TOLk4//xAAqEAABAgIIBQUAAAAAAAAAAAABAgMAEQQSEyAhIjAxI0FRYYFCYoKRov/aAAgBAQAGPwLQA6nRoyOrg0bTk0mfnRtFDO8a3jloJb9AxWe0ADAC+lDaSpasABFXd1WKzfCG0lSzsBFq9JVIP5v8JMkc1q2jJmdO7huYAmOHRnT8Y4tRodzMwFOzfX7tvqJASF3/xAAlEAABAgQFBQEAAAAAAAAAAAABESEAIDBBMVFhcZGBobHR8OH/2gAIAQEAAT8hoaFgotIoW7K9FzB4vUw8niiRhfBcnrQeuNqfrCBNgBABac8QLgTA21g7nLYTnmCgSkmG6G5sOQ9z3xtkPvpDaJGjnQZCTtuCEBDzWnMEQc38QISgG361WBMIDADAS//aAAwDAQACAAMAAAAQ/wD/AP8Aw/8A/wD8/wD/AP8A8z//APf8hfc88//EABoRAQADAAMAAAAAAAAAAAAAAAEAESAQITD/2gAIAQMBAT8Q8QaMXMLAB0cBcCY//8QAHBEAAQMFAAAAAAAAAAAAAAAAAQARIBAwMWFx/9oACAECAQE/EIObINdwD2iE5obCIf/EACMQAQABAgYDAAMAAAAAAAAAAAERACEgMDFBUWFxgaGRsfH/2gAIAQEAAT8QyP70LGTNMAnqX4HJW85cLAxeYTJEIlOS4CA+T0ZGBVj+23J5sHmdqNCQ6ABABjOEEaVaBTXtfFNi9iHt3xnK3Oi2Chtg4XRq+67+haZxA5ThI5MO7qXca1NbeFdwfI9rg+j2/qpEk0J/mI+1Ksrw4OpSelKAG82APIbPhChXWBgBoAaYf//Z'
    [IO.File]::WriteAllBytes("$temp_path\cmc_email_report_logo.jpg", $([Convert]::FromBase64String($logo)))
    [IO.File]::WriteAllBytes("$temp_path\cmc_email_report_round_header.jpg", $([Convert]::FromBase64String($round_header)))
}
$attachments = @("$temp_path\cmc_email_report_logo.jpg", "$temp_path\cmc_email_report_round_header.jpg")
function email_header {
    param($header_text)
    return '
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
<head>
	<!--[if gte mso 9]>
	<xml>
		<o:OfficeDocumentSettings>
		<o:AllowPNG/>
		<o:AllowSVG/>
		<o:PixelsPerInch>96</o:PixelsPerInch>
		</o:OfficeDocumentSettings>
	</xml>
	<![endif]-->
	<meta http-equiv="Content-type" content="text/html; charset=utf-8" />
	<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1" />
    <meta http-equiv="X-UA-Compatible" content="IE=edge" />
	<meta name="format-detection" content="date=no" />
	<meta name="format-detection" content="address=no" />
	<meta name="format-detection" content="telephone=no" />
	<meta name="x-apple-disable-message-reformatting" />
    <!--[if !mso]><!-->
	<link href="https://fonts.googleapis.com/css?family=Lato" rel="stylesheet">
    <!--<![endif]-->
	<title>CMC Markets</title>
	<!--[if gte mso 9]>
	<style type="text/css" media="all">
		sup { font-size: 100% !important; font-family:Lato, Helvetica, sans-serif; }
	</style>
	<![endif]-->
	<style type="text/css" media="screen">
		@import url(https://fonts.googleapis.com/css?family=Lato:400,400italic,700); /* Google fonts */
		body {'+ $css_body +'}
        h1 {'+ $css_h1 +'}
        h2 {'+ $css_h2 +'}
        h3 {'+ $css_h3 +'}
        h4 {'+ $css_h4 +'}
        h5 {'+ $css_h5 +'}
        h6 {'+ $css_h6 +'}
        p  {'+ $css_p +'}
        a  {'+ $css_a +'} 
		a:hover {'+ $css_a_hover +'}
	    .red    {'+ $css_red +'}
		.green  {'+ $css_green +'}
        .table_full_width { width:100%; }
        img { ms-interpolation-mode: bicubic; /* Allow smoother rendering of resized image in Internet Explorer */ }
    </style>
	<!--[if mso]>
		<style> body,table tr,table td,table th,a,p,h1,h2,h3,h4,h5,h6,span,table.MsoNormalTable {font-family: Helvetica ,Arial, sans-serif !important;  }</style>
    <!--<![endif]-->
</head>
<body style="'+ $css_body +'">
	<table width="100%" border="0" cellspacing="0" cellpadding="0" bgcolor="#071633">
		<tr>
			<td width="104" height="42" >
				<div width="104" height="42" style="font-size:0pt; line-height:0pt; text-align:center; width: 104px !important; min-width: 104px !important;">
					<img border="0" width="74" height="42" alt="" src="cid:cmc_email_report_logo.jpg" />
				</div>
			</td>
			<td style="color:#ffffff; font-family: Lato, Helvetica, sans-serif; text-align:left; padding-left:7px; white-space: nowrap !important;'+ $title +'">
               '+ $header_text +'
            </td>
			<td width="72" valign="bottom" style="vertical-align: bottom !important;">
				<div style="font-size:0pt; line-height:0pt; text-align:right; vertical-align: bottom !important;">
					<img border="0" width="72" height="72" alt="" src="cid:cmc_email_report_round_header.jpg" />
				</div>
			</td>
		</tr>
	</table>
	<table width="100" style="width:100%" border="0" cellspacing="0" cellpadding="0" bgcolor="#ffffff">'
}
function email_footer {
    param($time_start)
    $time_end = Get-Date #set end time
	$timespan = New-timespan -Start $time_start -End $time_end #calculate duration
    if($timespan.Days -gt 0) {
        $timespan_text = ' in '+ $timespan.Days +' days '+ $timespan.Hours +' hours '+ $timespan.Minutes +' minutes '+ $timespan.Seconds +'.'+ $timespan.Milliseconds +' seconds'
    }
    elseif($timespan.Hours -gt 0) {
        $timespan_text = ' in '+ $timespan.Hours +' hours '+ $timespan.Minutes +' minutes '+ $timespan.Seconds +'.'+ $timespan.Milliseconds +' seconds'
    }
    elseif($timespan.Minutes -gt 0) {
        $timespan_text = ' in '+ $timespan.Minutes +' minutes '+ $timespan.Seconds +'.'+ $timespan.Milliseconds +' seconds'
    }
    elseif($timespan.Seconds -gt 0) {
        $timespan_text = ' in '+ $timespan.Seconds +'.'+ $timespan.Milliseconds +' seconds'
    }
    elseif($timespan.Milliseconds -gt 0) {
        $timespan_text = ' in '+ '0.'+ $timespan.Milliseconds +' seconds'
    }
    return '
		<tr>
            <td width="100%" style="width:100%; min-width: 100%; padding-top:10px; padding-bottom:10px;">
			    <table width="100%" border="0" cellspacing="0" cellpadding="0" style="width:100%; min-width: 100%; background: #071633;" bgcolor="#071633">
                    <tr>
                        <td width="100%" style="width:100%; min-width: 100%; color:#ffffff; font-family: Lato, Helvetica, sans-serif;'+ $css_th +'">
				            <a style="color: #ffffff; cursor: default !important; pointer-events: none; text-decoration: none;" name="Email template version: '+ $email_template_version +'" href="#Email template version: '+ $email_template_version +'">Generated'+ $timespan_text +' on '+ $time_start.ToString("dd/MM/yyyy") +'</a>																
			            </td>
                    </tr>
                </table>
    	    </td>
	    </tr>
	</table>	
</body>
</html>'
}
function email_table {
    param($table, $table_full_width = $true) #by default tables are 100% width
    if($table_full_width) {
        $table_add_class = ' class="table_full_width" '
    }
    #remove all new lines in order to prepare for the followed regex optimisation
    $lines = remove_new_lines $table
    $table = $lines
    #cut the generated html frame at the start and end, so that we only end up with the table
    $table = $table -replace '<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Strict//EN"  "http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd"> <html xmlns="http://www.w3.org/1999/xhtml"> <head> <title>HTML TABLE</title> </head><body>', ''
    $table = $table -replace '</body></html>', ''
    #optimise table tag and header row
    $table = $table -replace '<table>', $('<table border="0" cellspacing="0" cellpadding="0" '+ $table_add_class +'>')
    $table = $table -replace '<th>', $('<th valign="top" style="position: relative; font-family: Lato, Helvetica, sans-serif; color: #ffffff; background: #071633; font-weight: normal; text-align: left; white-space: nowrap;'+ $css_th +'">')
    #optimise the first cell (without left border) [attention: this needs to be done before optimising all cells] 
    $table = $table -replace '<tr>[ \t]*?<td>', $('<tr><td valign="top" style="position: relative; font-family: Lato, Helvetica, sans-serif; color: #1b2429; text-align: left;'+ $css_td +'">')
    #optimise all cells except the first in a row
    $table = $table -replace '<td>', $('<td valign="top" style="position: relative; font-family: Lato, Helvetica, sans-serif; color: #1b2429; text-align: left;border-left: 1px dashed #00c5e8;'+ $css_td +'">')
    #regex: replace every second <tr> tag with background -> this will change the backgroundcolor of every second row
    $table = $table -replace '(<tr>(?:(?!<tr>).)*)<tr>((?:(?!<tr>).)*)', '$1<tr bgcolor=#e8e9ed>$2'
    #regex: add css style to links
    $table = $table -replace '<a ', $('<a style="'+ $css_a +'" ')
    #build the final frame around the table
    $table = '<!-- Table block --><tr><td style="padding: 3px 4px 8px 3px;"><table border="0" cellspacing="0" cellpadding="0" '+ $table_add_class +'><tr><td class="order" style="padding:0px 0px 0px 0px; border:1px solid #f2f2f5">'+ $table +'<tr></tr></table></td></tr><!-- END Table block -->'
    return $(custom_replacments($table))
}
function email_text_block {
    param($html_code)
    #check if any html tag within "<" and ">" exists as variable and if so, set the css properties directly as style tag within the html code (required for BlackBerry Android App)
    $html_code = remove_new_lines $html_code
    $tags = [Regex]::new('<([^\/]*?)>').Matches($html_code)
    $considered_tags = @()
    foreach($tag_long in $tags.Value) {
        if($considered_tags.Contains($tag_long) -eq $false) {
            $tag = $tag_long.SubString(1,$tag_long.length-1)
            $tag = $tag.SubString(0,$tag.length-1)
            $tag_short = $tag
            if($tag -match ' ') {
                $tag_short = [regex]::match($tag_short, '(.*?) ').Groups[1].Value
            }
            $contains_class = [regex]::match($tag, 'class="(.*?)"').Groups[1].Value 
            $css = ''
            if($contains_class) {
                $css = load_variable_from_string $contains_class
            }
            $css = $(load_variable_from_string $tag_short) + $css
            if($css -ne '') {
                $tag_replacement = '<'+ $tag +' style="'+ $css +'">'
                $html_code = $html_code -replace $([Regex]::Escape($tag_long)), $tag_replacement
            }
            $considered_tags += $tag_long
        }
    }
    #build frame around text block
    return '<tr><td style="padding: 0px 5px 0px 5px; color:#1b2429;">'+ $html_code +'</td></tr>'
}
function remove_new_lines {
    param($content)
    foreach($line in $content) {
        $line  = $line.replace([Environment]::NewLine,'')
        $line  = $line.replace('`r','')
        $line  = $line.replace('`t','')
        $line  = $line.replace('
','')
        $lines = $lines + $line.Trim()
    }
    return $lines
}
function load_variable_from_string {
    param($string)
    $return = ''
    $string = 'css_'+ $string
    if(Test-Path variable:global:$string) {
        $return = Get-Variable $string -ValueOnly
    }
    return $return
}
<#############################################################################################>
<# #  Custom settings of email design to be manipulated as needed                          # #>
<#############################################################################################>
#define here global font size and paddings (css code)
$default_text = 'padding:0; margin-bottom: 0px; color:#1b2429; font-family: Lato, Helvetica, sans-serif; text-align:left; font-weight: normal;'
$title        = 'font-size:21px;' #title text next to the CMC logo
$css_body     = $default_text +'display:block; min-width:100% !important; background:#ffffff; -webkit-text-size-adjust:none;'
$css_span     = 'font-family: Lato, Helvetica, sans-serif;' #used as refernece
$css_h1       = $default_text +'font-size:18px; margin-top: 8px;'
$css_h2       = $default_text +'font-size:16px; margin-top: 6px;'
$css_h3       = $default_text +'font-size:15px; margin-top: 4px;'
$css_h4       = $default_text +'font-size:14px; margin-top: 2px;'
$css_h5       = $default_text +'font-size:12px; margin-top: 2px;'
$css_h6       = $default_text +'font-size:12px; margin-top: 2px;'
$css_p        = $default_text +'font-size:12px; margin-top: 2px;'
$css_a        = 'color:#00deff; text-decoration:none;'
$css_a_hover  = 'color:#00deff; text-decoration:underline;'
$css_th       = 'font-size:14px; margin: 0px; padding:10px;'
$css_td       = 'font-size:12px; margin: 0px; padding:5px 10px 5px 10px; '
$css_red      = 'color: #C00000;' #color of text - if required, simply add this to the html tag as class (e.g.: <h1 class="red">
$css_green    = 'color: #008000;' #color of text - if required, simply add this to the html tag as class (e.g.: <h1 class="green">
#define here all special replacements within tables
function custom_replacments {
    param($table)
    $table = $table -replace '&quot;', '"'
    $table = $table -replace '&lt;', '<'
    $table = $table -replace '&gt;', '>'
    return $table
}

################################################################################################
##### End of general email report functionality                                            #####
##### Please feel free to adapt the code below ...                                         #####
################################################################################################

# Certificate validation remains enabled by default. Use the switch only when
# the server identity has been verified through another trusted channel.
$SqlCertificateOptions = @{}
if ($TrustServerCertificate) {
    if (-not (Get-Command Invoke-Sqlcmd).Parameters.ContainsKey('TrustServerCertificate')) {
        throw 'The installed SqlServer module does not support -TrustServerCertificate. Update the module or install a trusted SQL Server certificate.'
    }
    $SqlCertificateOptions.TrustServerCertificate = $true
    Write-Warning 'SQL Server certificate validation is bypassed for this run.'
}
function Test-SQLServerInstanceConnection {
	Param([string]$InstanceName)
	try
	{
		if(($SQLUser -ne "") -and ($SQLPwd -ne ""))
		{
			Invoke-Sqlcmd -Query "SELECT DB_NAME() as [Database]" -ServerInstance $InstanceName -Database "master" -username $SQLUser -password $SQLPwd -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop | Out-Null
		}
		else
		{
			Invoke-Sqlcmd -Query "SELECT DB_NAME() as [Database]" -ServerInstance $InstanceName -Database "master" -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop | Out-Null
		}
		return $true
	}
	catch
	{
		$script:SqlConnectionError = $_.Exception.Message
		return $false
	}
}

######################
# Validate Mailaddress
######################

if(!(ValidateEmailAddress -address $to))
{
	throw "Receipient address $to is not a valid mail address"
}
if(!(ValidateEmailAddress -address $from))
{
	throw "Sender adress $from is not a valid mail address"
}

#########################
# Test SQL Connection
#########################

Write-Output "Testing SQL-Server connection to SQLServerInstance $ServerInstance"
if(Test-SQLServerInstanceConnection -InstanceName $ServerInstance)
{
	Write-Output "SQL ServerConnection to SQLServerInstance $ServerInstance successful"	
}
else
{
	throw "SQL ServerConnection to SQLServerInstance $ServerInstance failed. $script:SqlConnectionError"
}

#########################
# SQL Queries
#########################

$Query_db_owner = @"
SELECT suser_sname(owner_sid) AS Owner, name AS Database_Name FROM sys.databases
ORDER BY Owner
"@

$Query_job_owner = @"
SELECT s.name AS Job_Name,l.name AS Login 
FROM msdb..sysjobs s 
LEFT JOIN master.sys.syslogins l ON s.owner_sid = l.sid 
ORDER BY Login;

"@

$Query_ag_owner = @"
SELECT ag.[name] AS AG_Name, p.[name] as Login 
FROM sys.availability_groups ag 
   JOIN sys.availability_replicas r ON ag.group_id = r.group_id
   JOIN sys.server_principals p ON r.owner_sid = p.[sid];

"@

$Query_mirroring_Endpoint_owner = @"
SELECT e.name as Endpoint_Name, pr.name AS Login
FROM sys.endpoints e
JOIN sys.server_principals pr ON e.principal_id = pr.principal_id
WHERE e.type_desc='DATABASE_MIRRORING';

"@




#########################
# Collecting Data
#########################

if(($SQLUser -ne "") -and ($SQLPwd -ne ""))
{
	$Result_db_owner = Invoke-Sqlcmd -Query $Query_db_owner -ServerInstance $ServerInstance -Database "master" -username $SQLUser -password $SQLPwd -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop
	
	$Result_job_owner = Invoke-Sqlcmd -Query $Query_job_owner -ServerInstance $ServerInstance -Database "master" -username $SQLUser -password $SQLPwd -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop

	$Result_ag_owner = Invoke-Sqlcmd -Query $Query_ag_owner -ServerInstance $ServerInstance -Database "master" -username $SQLUser -password $SQLPwd -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop

	$Result_mirroring_Endpoint_owner = Invoke-Sqlcmd -Query $Query_mirroring_Endpoint_owner -ServerInstance $ServerInstance -Database "master" -username $SQLUser -password $SQLPwd -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop
}
else
{
	$Result_db_owner = Invoke-Sqlcmd -Query $Query_db_owner -ServerInstance $ServerInstance -Database "master" -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop
	
	$Result_job_owner = Invoke-Sqlcmd -Query $Query_job_owner -ServerInstance $ServerInstance -Database "master" -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop

	$Result_ag_owner = Invoke-Sqlcmd -Query $Query_ag_owner -ServerInstance $ServerInstance -Database "master" -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop

	$Result_mirroring_Endpoint_owner = Invoke-Sqlcmd -Query $Query_mirroring_Endpoint_owner -ServerInstance $ServerInstance -Database "master" -QueryTimeout 300 @SqlCertificateOptions -ErrorAction Stop
}

#########################
# Output CSV
#########################
$CSV_db_owner = "$ScriptPath\db_owner.csv"
if([System.IO.File]::Exists($CSV_db_owner))
{
	Write-Output "File $CSV_db_owner exists, deleting file ..."
	Get-childitem $CSV_db_owner | Remove-Item -force
}
$Result_db_owner | export-csv $CSV_db_owner -notypeinformation


$CSV_job_owner = "$ScriptPath\job_owner.csv"
if([System.IO.File]::Exists($CSV_job_owner))
{
	Write-Output "File $CSV_job_owner exists, deleting file ..."
	Get-childitem $CSV_job_owner | Remove-Item -force
}
$Result_job_owner | export-csv $CSV_job_owner -notypeinformation


$CSV_ag_owner = "$ScriptPath\ag_owner.csv"
if([System.IO.File]::Exists($CSV_ag_owner))
{
	Write-Output "File $CSV_ag_owner exists, deleting file ..."
	Get-childitem $CSV_ag_owner | Remove-Item -force
}
$Result_ag_owner | export-csv $CSV_ag_owner -notypeinformation


$CSV_mirroring_Endpoint_owner = "$ScriptPath\mirroring_Endpoint_owner.csv"
if([System.IO.File]::Exists($CSV_mirroring_Endpoint_owner))
{
	Write-Output "File $CSV_mirroring_Endpoint_owner exists, deleting file ..."
	Get-childitem $CSV_mirroring_Endpoint_owner | Remove-Item -force
}
$Result_mirroring_Endpoint_owner | export-csv $CSV_mirroring_Endpoint_owner -notypeinformation

############################################
#########################
# Email Report
#########################
############################################

$HTMLResult_db_owner = $Result_db_owner | convertto-html -property Database_Name, Owner
$HTMLResult_job_owner = $Result_job_owner | convertto-html -property Job_Name,Login
$HTMLResult_ag_owner = $Result_ag_owner | convertto-html -property AG_Name, Login
$HTMLResult_mirroring_Endpoint_owner = $Result_mirroring_Endpoint_owner | convertto-html -property Endpoint_Name, Login

#########################
# Mail Settings
#########################
$SMTPServer = "smtp-internal.cmc.local"

#########################
$Subject = "SQL Server Login Ownership - $ServerInstance - $Today"

#define start time
$time_start = Get-Date
#########################
$MailMessage = email_header('SQL Server Login Ownership')

$MailMessage += @"
$(email_text_block "<p id='ServerInstance'><b>ServerInstance:</b> $ServerInstance</p>
<p><b>Date:</b> $Today</p>
<br>
<br>
<h1>Database Ownership</h1>")
$(email_table $HTMLResult_db_owner)
$(email_text_block "<h1>Job Ownership</h1>")
$(email_table $HTMLResult_job_owner)
$(email_text_block "<h1>Availability Group Ownership</h1>")
$(email_table $HTMLResult_ag_owner)
$(email_text_block "<h1>Mirroring/AG Endpoint Ownership</h1>")
$(email_table $HTMLResult_mirroring_Endpoint_owner)
$(email_footer $time_start)
"@

###########################
# Add CSV files as attachments
###########################
$attachments += @("$CSV_db_owner", "$CSV_ag_owner", "$CSV_mirroring_Endpoint_owner", "$CSV_job_owner")

Send-EmailStatusReportFailover -HTMLText $MailMessage

Stop-Transcript