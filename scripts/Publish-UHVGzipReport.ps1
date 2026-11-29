
<#
.SYNOPSIS
Compresses HTML reports and uploads them to a SharePoint library.

.DESCRIPTION
Writes .html.gz and .htm.gz files. For a folder, keeps the relative paths and
copies other files as-is so the report can use its existing assets. The
destination may already contain files, which SharePoint can overwrite.

.PARAMETER Path
An HTML file or a folder containing an HTML report and its assets.

.PARAMETER SiteUrl
The HTTPS URL of the destination SharePoint site.

.PARAMETER Folder
The site-relative destination folder, including the document library.

.PARAMETER ClientId
The Entra application ID used to connect with PnP.PowerShell.

.PARAMETER Tenant
The tenant name or ID. Required for device login.

.PARAMETER DeviceLogin
Use PnP device login instead of interactive authentication.

.PARAMETER OutputDirectory
Write the compressed report and its assets locally without connecting to SharePoint.

.EXAMPLE
.\scripts\Publish-UHVGzipReport.ps1 -Path .\Report.html -SiteUrl https://contoso.sharepoint.com/sites/Reports -Folder SiteAssets/Reports -ClientId <app-id>

.EXAMPLE
.\scripts\Publish-UHVGzipReport.ps1 -Path .\ReportFolder -OutputDirectory .\StagedReport
#>
[CmdletBinding(DefaultParameterSetName = 'Upload', SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory)]
    [string]$Path,

    [Parameter(Mandatory, ParameterSetName = 'Upload')]
    [uri]$SiteUrl,

    [Parameter(Mandatory, ParameterSetName = 'Upload')]
    [string]$Folder,

    [Parameter(Mandatory, ParameterSetName = 'Upload')]
    [string]$ClientId,

    [Parameter(ParameterSetName = 'Upload')]
    [string]$Tenant,

    [Parameter(ParameterSetName = 'Upload')]
    [switch]$DeviceLogin,

    [Parameter(Mandatory, ParameterSetName = 'Local')]
    [string]$OutputDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-ReportFiles {
    param([System.IO.FileSystemInfo]$Item)

    if ($Item.Attributes -band [IO.FileAttributes]::ReparsePoint) {
        throw "The report contains a link or junction: $($Item.FullName)"
    }

    if ($Item -is [IO.DirectoryInfo]) {
        foreach ($child in Get-ChildItem -LiteralPath $Item.FullName -Force) {
            Get-ReportFiles -Item $child
        }
    } elseif ($Item -is [IO.FileInfo]) {
        $Item
    }
}

function Write-GzipReport {
    param(
        [string]$Source,
        [string]$Destination,
        [IO.FileMode]$FileMode = [IO.FileMode]::CreateNew
    )

    $inputStream = [IO.File]::OpenRead($Source)
    try {
        $outputStream = [IO.File]::Open($Destination, $FileMode, [IO.FileAccess]::Write)
        $complete = $false
        try {
            $gzip = [IO.Compression.GZipStream]::new($outputStream, [IO.Compression.CompressionLevel]::Optimal, $true)
            try {
                $inputStream.CopyTo($gzip)
            } finally {
                $gzip.Dispose()
            }
            $complete = $true
        } finally {
            $outputStream.Dispose()
            if (-not $complete) {
                [IO.File]::Delete($Destination)
            }
        }
    } finally {
        $inputStream.Dispose()
    }
}

$source = Get-Item -LiteralPath $Path
if ($source -isnot [IO.DirectoryInfo] -and ($source -isnot [IO.FileInfo] -or $source.Extension -notin '.html', '.htm')) {
    throw 'Choose an .html or .htm file, or a folder containing an HTML report.'
}

$plan = [System.Collections.Generic.List[object]]::new()
$destinations = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$compressCount = 0
foreach ($file in Get-ReportFiles -Item $source) {
    $relative = $file.Name
    if ($source -is [IO.DirectoryInfo]) {
        $relative = $file.FullName.Substring($source.FullName.Length).TrimStart('\', '/')
    }
    $compress = $file.Extension -in '.html', '.htm'
    if ($compress) {
        $relative += '.gz'
        $compressCount++
    }
    if (-not $destinations.Add($relative)) {
        throw "Two source files map to the same destination: $relative"
    }
    $plan.Add([pscustomobject]@{
        File = $file
        RelativePath = $relative
        Compress = $compress
    })
}
if ($compressCount -eq 0) {
    throw 'The source folder does not contain any .html or .htm files.'
}

$upload = $PSCmdlet.ParameterSetName -eq 'Upload'
if ($upload) {
    if (-not $SiteUrl.IsAbsoluteUri -or $SiteUrl.Scheme -ne 'https' -or $SiteUrl.UserInfo) {
        throw 'SiteUrl must be an absolute HTTPS URL.'
    }
    if ($DeviceLogin -and -not $Tenant) {
        throw 'Tenant is required with DeviceLogin.'
    }
    $destination = "$($SiteUrl.AbsoluteUri.TrimEnd('/'))/$($Folder.Trim('/'))"
    $action = "Upload or replace $($plan.Count) report files"
} else {
    $destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
    if ($source -is [IO.DirectoryInfo]) {
        $sourcePrefix = $source.FullName.TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
        $targetPrefix = $destination.TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
        if ($targetPrefix.StartsWith($sourcePrefix, [StringComparison]::OrdinalIgnoreCase)) {
            throw 'Choose an output directory outside the source folder.'
        }
    }
    foreach ($item in $plan) {
        if (Test-Path -LiteralPath (Join-Path $destination $item.RelativePath)) {
            throw "The local output already exists: $($item.RelativePath)"
        }
    }
    $action = "Write $($plan.Count) report files"
}

if (-not $PSCmdlet.ShouldProcess($destination, $action)) {
    return
}

if ($upload) {
    if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
        throw 'Install PnP.PowerShell in a supported PowerShell 7 version to upload reports.'
    }
    $connect = @{ Url = $SiteUrl.AbsoluteUri; ClientId = $ClientId; ReturnConnection = $true }
    if ($Tenant) {
        $connect.Tenant = $Tenant
    }
    if ($DeviceLogin) {
        $connect.DeviceLogin = $true
    } else {
        $connect.Interactive = $true
    }
    $connection = Connect-PnPOnline @connect
}

# Upload shared assets before the pages that need them.
foreach ($item in $plan | Sort-Object Compress) {
    $tempPath = $null
    try {
        if ($upload) {
            $outputPath = $item.File.FullName
            if ($item.Compress) {
                $tempPath = [IO.Path]::GetTempFileName()
                Write-GzipReport -Source $outputPath -Destination $tempPath -FileMode Create
                $outputPath = $tempPath
            }

            $subfolder = [IO.Path]::GetDirectoryName($item.RelativePath)
            $targetFolder = $Folder.Trim('/')
            if ($subfolder) {
                $targetFolder += '/' + $subfolder.Replace('\', '/')
            }
            $null = Add-PnPFile -Path $outputPath -Folder $targetFolder -NewFileName ([IO.Path]::GetFileName($item.RelativePath)) -Connection $connection
        } else {
            $outputPath = Join-Path $destination $item.RelativePath
            $null = [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($outputPath))
            if ($item.Compress) {
                Write-GzipReport -Source $item.File.FullName -Destination $outputPath
            } else {
                [IO.File]::Copy($item.File.FullName, $outputPath)
            }
        }

        [pscustomobject]@{
            Path = $item.RelativePath.Replace('\', '/')
            OriginalBytes = $item.File.Length
            PublishedBytes = (Get-Item -LiteralPath $outputPath).Length
        }
    } finally {
        if ($tempPath) {
            [IO.File]::Delete($tempPath)
        }
    }
}
