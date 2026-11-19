#requires -Version 7.0
<#
.SYNOPSIS
Operator-run native Power Platform solution capture/import companion.
.DESCRIPTION
Authenticate PAC independently before running this script. No authentication or
credential storage is performed here. Capture exports the published authoring
snapshot; it does not publish customizations. Imports can activate or restart
flows, even without --activate-plugins. A successful import is not runtime
verification. Inspect native import history before retrying any failed or
interrupted import; this script never retries automatically.

The deployment bundle contains deployment.json, solution.zip (unchanged), and
deployment-settings.json. Its fingerprint is SHA256 of the UTF8, LF-joined fields
solutionId,releaseId,artifactId,sha256,settingsSha256,environment.id,
environment.tenantId,environment.environmentId,environment.dataverseUrl,
sharePoint.id,sharePoint.destination.url (no final newline).
PAC flags: https://learn.microsoft.com/power-platform/developer/cli/reference/solution
.EXAMPLE
pwsh .\power-platform.ps1 -Action Capture -EnvironmentUrl https://org.crm.dynamics.com -SolutionName Research -OutputPath .\new-capture
.EXAMPLE
pwsh .\power-platform.ps1 -Action Deploy -BundlePath .\bundle -ConfirmEnvironment 'tenant-guid/environment-id' -ConfirmSolution 'solution-id/release-id' -ApproveActivationRisk
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('Capture', 'Deploy')][string]$Action,
    [string]$EnvironmentUrl,
    [string]$SolutionName,
    [string]$OutputPath,
    [string]$BundlePath,
    [string]$ConfirmEnvironment,
    [string]$ConfirmSolution,
    [switch]$ApproveActivationRisk
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false
$utf8 = [System.Text.UTF8Encoding]::new($false, $true)
$receipt = $null
$receiptPath = $null
$pacExitCode = $null
$importStarted = $false
$captureCreated = $false
$captureDirectory = $null
$failure = 'PreflightFailed'
$logPath = $null

function Assert-True($Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Assert-Text($Value, [int]$Max = 512, [switch]$AllowEmpty) {
    Assert-True ($Value -is [string] -and $Value.Length -le $Max -and
        ($AllowEmpty -or $Value.Length -gt 0) -and $Value -notmatch '[\x00-\x1f\x7f]') 'Invalid text field.'
}

function Assert-Shape($Value, [string[]]$Names) {
    Assert-True ($Value -is [System.Collections.IDictionary]) 'Expected a JSON object.'
    Assert-True ($Value.Count -eq $Names.Count) 'Unexpected or missing JSON fields.'
    foreach ($name in $Names) {
        Assert-True ($Value.Contains($name)) 'Unexpected or missing JSON fields.'
    }
}

function Assert-Guid($Value) {
    Assert-Text $Value 36
    Assert-True ($Value -cmatch '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$') 'Invalid GUID.'
}

function Assert-Url($Value, [switch]$Origin, [switch]$AllowHttp) {
    Assert-Text $Value 2048
    $uri = $null
    Assert-True ([Uri]::TryCreate($Value, [UriKind]::Absolute, [ref]$uri)) 'Invalid HTTPS URL.'
    Assert-True (($uri.Scheme -ceq 'https' -or ($AllowHttp -and $uri.Scheme -ceq 'http')) -and
        $uri.Host -and -not $uri.UserInfo -and -not $uri.Query -and -not $uri.Fragment -and
        $Value -notmatch '[\\\s]' -and $Value -notmatch '(?i)%2f|%5c') 'Invalid web URL.'
    if ($Origin) {
        Assert-True ($uri.AbsolutePath -eq '/' -and
            ($Value -ceq $uri.GetLeftPart([UriPartial]::Authority) -or
             $Value -ceq ($uri.GetLeftPart([UriPartial]::Authority) + '/'))) 'Dataverse URL must be an HTTPS origin.'
    }
}

function Assert-WebIdentity($Value) {
    Assert-Shape $Value @('url', 'siteId', 'webId')
    Assert-Url $Value.url -AllowHttp
    Assert-Guid $Value.siteId
    Assert-Guid $Value.webId
}

function Assert-NoCredentials([string]$Text) {
    Assert-True ($Text -notmatch '(?i)(password|passwd|client[_ -]?secret|access[_ -]?token|refresh[_ -]?token|api[_ -]?key|private[_ -]?key|authorization|credential)' -and
        $Text -notmatch '(?i)([?&](sig|token|key|code|secret|password|client_secret)=|Bearer\s+\S+|-----BEGIN .*PRIVATE KEY|AccountKey=|SharedAccessSignature=|eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.)') 'Credential-like content is prohibited.'
}

function Assert-JsonKeys([System.Text.Json.JsonElement]$Element) {
    if ($Element.ValueKind -eq [System.Text.Json.JsonValueKind]::Object) {
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($property in $Element.EnumerateObject()) {
            Assert-True ($seen.Add($property.Name)) 'Duplicate JSON property.'
            Assert-JsonKeys $property.Value
        }
    } elseif ($Element.ValueKind -eq [System.Text.Json.JsonValueKind]::Array) {
        foreach ($item in $Element.EnumerateArray()) { Assert-JsonKeys $item }
    }
}

function Read-Json([string]$Path) {
    $file = Get-Item -LiteralPath $Path
    Assert-True (-not $file.PSIsContainer -and -not ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -and
        $file.Length -gt 0 -and $file.Length -le 2MB) 'Invalid JSON file.'
    $text = $utf8.GetString([IO.File]::ReadAllBytes($file.FullName))
    $document = [System.Text.Json.JsonDocument]::Parse($text)
    try { Assert-JsonKeys $document.RootElement } finally { $document.Dispose() }
    return ConvertFrom-Json -InputObject $text -AsHashtable -Depth 40 -NoEnumerate
}

function Get-Hash([string]$Path) {
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
}

function Get-Fingerprint($Manifest) {
    $values = @($Manifest.solutionId, $Manifest.releaseId, $Manifest.artifactId, $Manifest.sha256,
        $Manifest.settingsSha256, $Manifest.environment.id, $Manifest.environment.tenantId,
        $Manifest.environment.environmentId, $Manifest.environment.dataverseUrl,
        $Manifest.sharePoint.id, $Manifest.sharePoint.destination.url)
    return [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($utf8.GetBytes(($values -join "`n")))).ToLowerInvariant()
}

function Assert-Settings($Settings) {
    Assert-Shape $Settings @('EnvironmentVariables', 'ConnectionReferences')
    foreach ($key in @('EnvironmentVariables', 'ConnectionReferences')) {
        Assert-True ($Settings[$key] -is [array] -and $Settings[$key].Count -le 500) 'Invalid settings mappings.'
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($item in $Settings[$key]) {
            if ($key -eq 'EnvironmentVariables') {
                Assert-Shape $item @('SchemaName', 'Value')
                Assert-True ($item.SchemaName -is [string] -and $item.SchemaName -cmatch '^[A-Za-z_][A-Za-z0-9_]{0,255}$') 'Invalid environment variable mapping.'
                Assert-True ($seen.Add($item.SchemaName)) 'Duplicate environment variable mapping.'
                Assert-Text $item.Value 8192 -AllowEmpty
            } else {
                Assert-Shape $item @('LogicalName', 'ConnectionId', 'ConnectorId')
                Assert-True ($item.LogicalName -is [string] -and $item.LogicalName -cmatch '^[A-Za-z_][A-Za-z0-9_]{0,255}$') 'Invalid connection mapping.'
                Assert-True ($seen.Add($item.LogicalName)) 'Duplicate connection mapping.'
                Assert-Text $item.ConnectionId 1024
                Assert-Text $item.ConnectorId 1024
                Assert-True ($item.ConnectionId -cmatch '^[A-Za-z0-9_./-]+$' -and
                    $item.ConnectorId -cmatch '^/providers/Microsoft\.PowerApps/apis/[A-Za-z0-9_-]+$') 'Invalid connection identifiers.'
            }
            foreach ($value in $item.Values) { Assert-NoCredentials $value }
        }
    }
}

function Read-Solution([string]$Path) {
    $file = Get-Item -LiteralPath $Path
    Assert-True (-not $file.PSIsContainer -and -not ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -and
        $file.Length -ge 22 -and $file.Length -le 20MB) 'Invalid native solution ZIP.'
    $zip = [IO.Compression.ZipFile]::OpenRead($file.FullName)
    try {
        Assert-True ($zip.Entries.Count -gt 0 -and $zip.Entries.Count -le 1000) 'ZIP entry limits exceeded.'
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $expanded = 0L
        $manifestXml = $null
        $supported = $false
        foreach ($entry in $zip.Entries) {
            $name = $entry.FullName
            Assert-True ($name.Length -le 1024 -and $name -notmatch '(^/|\\|:|[\x00-\x1f]|\.\.)' -and
                $seen.Add($name) -and (($entry.ExternalAttributes -shr 16) -band 0xf000) -ne 0xa000) 'Unsafe or duplicate ZIP entry.'
            $expanded += $entry.Length
            Assert-True ($entry.Length -le 20MB -and $expanded -le 100MB) 'ZIP expanded limits exceeded.'
            if ($name.EndsWith('/')) { continue }
            if ($name -cmatch '^Workflows/.+\.json$' -or $name -cmatch '^CanvasApps/.+\.msapp$') { $supported = $true }
            $stream = $entry.Open()
            $memory = [IO.MemoryStream]::new()
            try {
                $buffer = [byte[]]::new(8192)
                $count = 0L
                while (($read = $stream.Read($buffer, 0, $buffer.Length)) -gt 0) {
                    $count += $read
                    Assert-True ($count -le $entry.Length -and $count -le 20MB) 'ZIP expanded size mismatch.'
                    $memory.Write($buffer, 0, $read)
                }
                Assert-True ($count -eq $entry.Length) 'ZIP expanded size mismatch.'
                if ($name -match '\.(json|xml)$') {
                    Assert-True ($count -le 2MB) 'ZIP metadata limits exceeded.'
                    $text = $utf8.GetString($memory.ToArray())
                    Assert-NoCredentials $text
                    if ($name -match '\.xml$') {
                        $settings = [Xml.XmlReaderSettings]::new()
                        $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
                        $settings.XmlResolver = $null
                        $settings.MaxCharactersInDocument = 2MB
                        $reader = [Xml.XmlReader]::Create([IO.StringReader]::new($text), $settings)
                        try {
                            $xml = [Xml.XmlDocument]::new()
                            $xml.XmlResolver = $null
                            $xml.Load($reader)
                            if ($name -ceq 'solution.xml') { $manifestXml = $xml }
                        } finally { $reader.Dispose() }
                    } else {
                        $json = [System.Text.Json.JsonDocument]::Parse($text)
                        try { Assert-JsonKeys $json.RootElement } finally { $json.Dispose() }
                    }
                }
            } finally { $stream.Dispose(); $memory.Dispose() }
        }
        Assert-True ($null -ne $manifestXml -and $supported) 'Native solution.xml and flow or canvas support are required.'
        $node = $manifestXml.SelectNodes('/ImportExportXml/SolutionManifest')
        Assert-True ($node.Count -eq 1) 'Invalid native solution manifest.'
        $result = @{}
        foreach ($key in @('UniqueName', 'Version', 'Managed')) {
            $values = $node[0].SelectNodes($key)
            Assert-True ($values.Count -eq 1) 'Invalid native solution identity.'
            $result[$key] = $values[0].InnerText
        }
        Assert-True ($result.UniqueName -cmatch '^[A-Za-z_][A-Za-z0-9_]{0,255}$' -and
            $result.Version -cmatch '^\d+\.\d+\.\d+\.\d+$' -and $result.Managed -cmatch '^[01]$') 'Invalid native solution identity.'
        return $result
    } finally { $zip.Dispose() }
}

function Invoke-Pac([string[]]$Arguments) {
    # PAC may print sensitive diagnostics. Keep a bounded, redacted local log,
    # never copy native output into the receipt or the console.
    $writer = [IO.StreamWriter]::new($logPath, $false, $utf8)
    try {
        $script:pacExitCode = $null
        $global:LASTEXITCODE = 0
        $written = 0
        & $pac.Source @Arguments 2>&1 | ForEach-Object {
            $line = [string]$_
            $line = $line -replace '(?i)(https?://[^\s?]+)\?[^\s]+', '$1?[REDACTED]'
            $line = $line -replace '(?i)(Bearer\s+)\S+', '$1[REDACTED]'
            if ($line -match '(?i)(password|secret|token|credential|authorization|api.?key|AccountKey|SharedAccessSignature|PRIVATE KEY|eyJ[A-Za-z0-9_-]+\.)') {
                $line = '[REDACTED diagnostic line]'
            }
            if ($written -lt 65536) {
                $line = $line.Substring(0, [Math]::Min($line.Length, 65536 - $written))
                $writer.WriteLine($line)
                $written += $line.Length + 2
            }
        }
        $script:pacExitCode = $LASTEXITCODE
        Assert-True ($pacExitCode -eq 0) 'PAC operation failed.'
    } finally { $writer.Dispose() }
}

try {
    if ($Action -eq 'Deploy') {
        Assert-Text $BundlePath 4096
        $directory = Get-Item -LiteralPath $BundlePath
        Assert-True ($directory.PSIsContainer -and -not ($directory.Attributes -band [IO.FileAttributes]::ReparsePoint)) 'Invalid bundle directory.'
        $runId = [Guid]::NewGuid().ToString()
        $receiptPath = Join-Path $directory.FullName "deployment-result-$runId.json"
        $logPath = Join-Path $directory.FullName "deployment-output-$runId.log"
        $receipt = [ordered]@{
            formatVersion = 1; runId = $runId; started = [DateTime]::UtcNow.ToString('o')
            finished = ''; status = 'PreflightFailed'; solutionId = $null; releaseId = $null
            artifactId = $null; sha256 = $null; settingsSha256 = $null; fingerprint = $null
            environment = $null; sharePoint = $null; exitCode = $null
            runtimeVerified = $false; logFile = [IO.Path]::GetFileName($logPath)
            error = 'Preflight did not complete. No import was started.'
        }
    }
    $pac = Get-Command pac -CommandType Application, ExternalScript -ErrorAction SilentlyContinue | Select-Object -First 1
    Assert-True ($null -ne $pac) 'PAC is unavailable. Install PAC separately and authenticate independently.'
    if ($Action -eq 'Capture') {
        Assert-True (-not $BundlePath -and -not $ConfirmEnvironment -and -not $ConfirmSolution -and -not $ApproveActivationRisk) 'Unexpected capture parameters.'
        Assert-Url $EnvironmentUrl -Origin
        Assert-True ($SolutionName -cmatch '^[A-Za-z_][A-Za-z0-9_]{0,255}$') 'A solution unique name is required.'
        Assert-Text $OutputPath 4096
        Assert-True (-not (Test-Path -LiteralPath $OutputPath)) 'Capture output must be a new directory.'
        $captureDirectory = [IO.Path]::GetFullPath($OutputPath)
        $null = New-Item -ItemType Directory -Path $captureDirectory
        $captureCreated = $true
        $packagePath = Join-Path $captureDirectory 'solution.zip'
        $logPath = Join-Path $captureDirectory 'capture-output.log'
        Write-Host 'Capturing The Published Authoring Snapshot. No Publish Is Performed.'
        Invoke-Pac @('solution', 'export', '--environment', $EnvironmentUrl, '--name', $SolutionName, '--path', $packagePath)
        $native = Read-Solution $packagePath
        Assert-True ($native.UniqueName -ceq $SolutionName) 'Exported solution identity mismatch.'
        Write-Host "Capture Complete. SHA256: $(Get-Hash $packagePath)"
    } else {
        Assert-True (-not $EnvironmentUrl -and -not $SolutionName -and -not $OutputPath) 'Unexpected deploy parameters.'
        $manifest = Read-Json (Join-Path $directory.FullName 'deployment.json')
        Assert-Shape $manifest @('formatVersion', 'solutionId', 'releaseId', 'artifactId', 'sha256',
            'settingsSha256', 'packageFile', 'settingsFile', 'environment', 'sharePoint', 'fingerprint')
        Assert-True ($manifest.formatVersion -is [long] -and $manifest.formatVersion -eq 1) 'Unsupported bundle format.'
        foreach ($key in @('solutionId', 'releaseId', 'artifactId')) { Assert-Text $manifest[$key] 128 }
        foreach ($key in @('sha256', 'settingsSha256', 'fingerprint')) {
            Assert-True ($manifest[$key] -is [string] -and $manifest[$key] -cmatch '^[a-f0-9]{64}$') 'Invalid hash.'
        }
        Assert-True ($manifest.packageFile -ceq 'solution.zip' -and $manifest.settingsFile -ceq 'deployment-settings.json') 'Unsafe bundle file path.'
        $environment = $manifest.environment
        Assert-Shape $environment @('id', 'label', 'tenantId', 'environmentId', 'cloud', 'dataverseUrl', 'environment')
        Assert-True ($environment.id -is [string] -and $environment.id -cmatch '^[a-fA-F0-9]{32}$') 'Invalid environment identity.'
        Assert-Guid $environment.tenantId
        Assert-Text $environment.label 256
        Assert-Text $environment.environmentId 128
        Assert-True ($environment.environmentId -cmatch '^(Default-)?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$') 'Invalid Power Platform environment ID.'
        Assert-Text $environment.cloud 64
        Assert-True (@('Dev', 'Test', 'Production') -ccontains $environment.environment) 'Invalid environment classification.'
        Assert-Url $environment.dataverseUrl -Origin
        $sharePoint = $manifest.sharePoint
        Assert-Shape $sharePoint @('id', 'solutionId', 'label', 'environment', 'storage', 'destination', 'registry')
        Assert-Text $sharePoint.id 128
        Assert-True ($sharePoint.solutionId -ceq $manifest.solutionId -and
            (@('Dev', 'Test', 'Production') -ccontains $sharePoint.environment)) 'SharePoint target solution or environment mismatch.'
        Assert-Text $sharePoint.label 256
        Assert-Text $sharePoint.registry 512
        Assert-WebIdentity $sharePoint.storage
        Assert-WebIdentity $sharePoint.destination
        $packagePath = Join-Path $directory.FullName $manifest.packageFile
        $settingsPath = Join-Path $directory.FullName $manifest.settingsFile
        $settings = Read-Json $settingsPath
        Assert-Settings $settings
        $native = Read-Solution $packagePath
        Assert-True ((Get-Hash $packagePath) -ceq $manifest.sha256 -and
            (Get-Hash $settingsPath) -ceq $manifest.settingsSha256 -and
            (Get-Fingerprint $manifest) -ceq $manifest.fingerprint) 'Bundle integrity mismatch.'
        foreach ($key in @('solutionId', 'releaseId', 'artifactId', 'sha256', 'settingsSha256', 'fingerprint', 'environment', 'sharePoint')) {
            $receipt[$key] = $manifest[$key]
        }
        Assert-True ($ConfirmEnvironment -ceq ($environment.tenantId + '/' + $environment.environmentId)) 'Exact tenantId/environmentId confirmation is required.'
        Assert-True ($ConfirmSolution -ceq ($manifest.solutionId + '/' + $manifest.releaseId)) 'Exact solutionId/releaseId confirmation is required.'
        Assert-True $ApproveActivationRisk.IsPresent 'Explicit activation/restart risk approval is required.'
        # Persist an uncertain outcome before starting native work. A killed
        # process must never leave behind a successful or retry-safe receipt.
        $receipt.status = 'ImportFailed'
        $receipt.error = 'Import outcome uncertain. Inspect native import history before any retry.'
        [IO.File]::WriteAllText($receiptPath, ($receipt | ConvertTo-Json -Depth 20), $utf8)
        $importStarted = $true
        Write-Host "Native Solution: $($native.UniqueName) $($native.Version)"
        Write-Host 'Import Can Activate Or Restart Flows. No Runtime Verification Is Performed.'
        Invoke-Pac @('solution', 'import', '--environment', $environment.dataverseUrl,
            '--path', $packagePath, '--settings-file', $settingsPath)
        $receipt.status = 'ImportSucceeded'
        $receipt.error = ''
    }
} catch {
    if ($captureCreated) {
        # A rejected/partial native export must not remain as a usable capture.
        $rejected = Join-Path $captureDirectory 'solution.zip'
        if (Test-Path -LiteralPath $rejected) { Remove-Item -LiteralPath $rejected -Force }
    }
    if ($importStarted) {
        $failure = 'ImportFailed'
        if ($receipt) { $receipt.status = $failure }
        [Console]::Error.WriteLine('Import Failed Or Outcome Uncertain. Inspect Native Import History Before Retrying.')
    } else {
        # Do not echo arbitrary JSON, native output, credentials or exception data.
        [Console]::Error.WriteLine('Preflight Failed. Check PAC Availability, Bundle Integrity, Target And Solution Confirmations, And Activation Risk Approval.')
    }
    $script:failed = $true
} finally {
    if ($receipt) {
        $receipt.finished = [DateTime]::UtcNow.ToString('o')
        $receipt.exitCode = $pacExitCode
        [IO.File]::WriteAllText($receiptPath, ($receipt | ConvertTo-Json -Depth 20), $utf8)
        Write-Host "Receipt: $receiptPath"
    }
}
if (Get-Variable failed -Scope Script -ErrorAction SilentlyContinue) { exit 1 }
