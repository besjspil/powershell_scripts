Ensure you have PowerShell correctly configured along with the SqlServer module installed:

Run PowerShell with your adm-… account

Check execution policy and set to "unrestricted" if necessary:

Get-ExecutionPolicy

Set-ExecutionPolicy unrestricted

Install and import SqlServer module, if not installed:

Get-Module -ListAvailable -Name SqlServer

Install-Module -Name SqlServer

Import-Module SqlServer

 

Edit the email recipient address in the PowerShell script:

Run command in Powershell:



PS C:\Temp> .\SQL_Server_User_Ownership_Report.ps1 'PSVUK3WSQM401\P04SQMSQL' -TrustServerCertificate
PS C:\Temp> .\SQL_Server_User_Ownership_Report.ps1 'PSVUK2WSQM401\P04SQMSQL' -TrustServerCertificate
