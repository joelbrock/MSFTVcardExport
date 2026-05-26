<#
	.SYNOPSIS
	Export M365 users to a Google-Contacts-friendly vCard 3.0 file with a CSV sidecar.
#>

[CmdletBinding()]
param(
	[string]   $OutFile,
	[string]   $CsvFile,
	[string[]] $SkuPartNumbers = @(),
	[switch]   $IncludeDisabled,
	[switch]   $NoPhotos,
	[switch]   $NoCsv,
	[switch]   $ListSkus
)

#Requires -Modules Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement

Connect-MgGraph -Scopes "User.Read.All","Organization.Read.All" -NoWelcome | Out-Null

if ($ListSkus) {
	Get-MgSubscribedSku | Sort-Object SkuPartNumber |
		 Select-Object SkuPartNumber, SkuId,
		 	@{n='Consumed';e={$_.ConsumedUnits}},
			@{n='Enabled' ;e={$_.PrepaidUnits.Enabled}}
	return
}

if (-not $OutFile) {
	$stamp   = Get-Date -Format "yyyy-MM-dd"
	$OutFile = Join-Path $PWD "M365-Directory_$stamp.vcf"
}
if (-not $CsvFile) { $CsvFile = [IO.Path]::ChangeExtension($OutFile, ".csv") }

function Escape-V ([string]$v) {
	if ([string]::IsNullOrEmpty($v)) { return "" }
	($v -replace '\\','\\\\' -replace ';','\;' -replace ',','\,' -replace "`r?`n",'\n')
}

function Fold-Line ([string]$line) {
	if ($line.Length -le 75) { return $line }
	$parts = @($line.Substring(0,75))
	$i = 75
	while ($i -lt $line.Length) {
		$len = [Math]::Min(74, $line.Length - $i)
		$parts += " " + $line.Substring($i, $len)
		$i += $len
	}
	$parts -join "`r`n"
}

# Resolve requested SKU part numbers → GUIDs
$wantedSkuIds = $null
if ($SkuPartNumbers.Count -gt 0) {
	$tenantSkus   = Get-MgSubscribedSku
	$wantedSkuIds = $tenantSkus |
		Where-Object { $SkuPartNumbers -contains $_.SkuPartNumber } |
		ForEach-Object { $_.SkuId.ToString() }
	if (-not $wantedSkuIds) {
		throw "None of the requested SKU part numbers were found. Run with -ListSkus to see what's available."
	}
	Write-Host "Filtering to SKUs: $($SkuPartNumbers -join ', ')"
}

$filter = if ($IncludeDisabled) { $null } else { "accountEnabled eq true" }
Write-Host "Fetching users..."
$all = Get-MgUser -All -Filter $filter `
	-Property Id,DisplayName,GivenName,Surname,JobTitle,Department,CompanyName,BusinessPhones,MobilePhone,Mail,UserPrincipalName,AssignedLicenses

$users = if ($wantedSkuIds) {
	$all | Where-Object {
		$userSkus = $_.AssignedLicenses.SkuId | ForEach-Object { $_.ToString() }
		($userSkus | Where-Object { $wantedSkuIds -contains $_ }).Count -gt 0
	}
} else {
	$all | Where-Object { $_.AssignedLicenses.Count -gt 0 }
}
Write-Host "Matched $($users.Count) users"

$vcf = [IO.StreamWriter]::new($OutFile, $false, [Text.UTF8Encoding]::new($false))
$vcf.NewLine = "`r`n"

$csvRows = New-Object Collections.Generic.List[object]
$photoCount = 0

foreach ($u in $users) {
	$email = if ($u.Mail) { $u.Mail } else { $u.UserPrincipalName }
	$org   = Escape-V $u.CompanyName
	$dept  = Escape-V $u.Department
	$work  = ($u.BusinessPhones | Where-Object { $_ }) -join ", "

	$vcf.WriteLine("BEGIN:VCARD")
	$vcf.WriteLine("VERSION:3.0")
	$vcf.WriteLine("FN:$(Escape-V $u.DisplayName)")
	$vcf.WriteLine("N:$(Escape-V $u.Surname);$(Escape-V $u.GivenName);;;")
	if ($u.JobTitle)    { $vcf.WriteLine("TITLE:$(Escape-V $u.JobTitle)") }
	if ($org -or $dept) { $vcf.WriteLine("ORG:$org;$dept") }
	if ($email)         { $vcf.WriteLine("EMAIL;TYPE=INTERNET,WORK:$email") }
	foreach ($p in @($u.BusinessPhones)) {
		if ($p) { $vcf.WriteLine("TEL;TYPE=WORK,VOICE:$(Escape-V $p)") }
	}
	if ($u.MobilePhone) { $vcf.WriteLine("TEL;TYPE=CELL,VOICE:$(Escape-V $u.MobilePhone)") }

	$hadPhoto = $false
	if (-not $NoPhotos) {
		$tmp = [IO.Path]::GetTempFileName()
		try {
			Get-MgUserPhotoContent -UserId $u.Id -OutFile $tmp -ErrorAction Stop
			$bytes = [IO.File]::ReadAllBytes($tmp)
			if ($bytes.Length -gt 0) {
				$b64 = [Convert]::ToBase64String($bytes)
				$vcf.WriteLine((Fold-Line "PHOTO;ENCODING=b;TYPE=JPEG:$b64"))
				$hadPhoto = $true
				$photoCount++
			}
		} catch { }
		finally { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
	}
	$vcf.WriteLine("END:VCARD")

	if (-not $NoCsv) {
		$csvRows.Add([pscustomobject]@{
			DisplayName = $u.DisplayName
			GivenName   = $u.GivenName
			Surname     = $u.Surname
			Email       = $email
			JobTitle    = $u.JobTitle
			Department  = $u.Department
			Company     = $u.CompanyName
			WorkPhones  = $work
			MobilePhone = $u.MobilePhone
			HasPhoto    = $hadPhoto
			UPN         = $u.UserPrincipalName
		})
	}
}
$vcf.Close()
Write-Host "Wrote $OutFile  ($($users.Count) contacts, $photoCount photos)"

if (-not $NoCsv) {
	$csvRows | Export-Csv -Path $CsvFile -NoTypeInformation -Encoding UTF8
	Write-Host "Wrote $CsvFile"
}

Disconnect-MgGraph | Out-Null