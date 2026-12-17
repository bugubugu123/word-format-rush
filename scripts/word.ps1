#Requires -Version 7.0
# PowerShell 7+ on Windows / locally installed Microsoft Word. Use trusted local files only.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Source,
    [string]$Output,
    [string]$Pdf,
    [string]$Receipt,
    [switch]$Refresh,
    [string]$Python = 'python'
)
$ErrorActionPreference = 'Stop'

# Keep the same shared lock as the Python commands until all Word cleanup has finished.
# Only the fixed checker path is passed to the child. The manuscript path stays here.
$versionGuard = [System.Diagnostics.Process]::new()
$versionGuard.StartInfo.FileName = $Python
$versionGuard.StartInfo.UseShellExecute = $false
$versionGuard.StartInfo.RedirectStandardInput = $true
$versionGuard.StartInfo.RedirectStandardOutput = $true
$versionGuard.StartInfo.CreateNoWindow = $true
foreach ($argument in @('-I', '-B', '-X', 'utf8', (Join-Path $PSScriptRoot 'check_update.py'), '--hold')) {
    $versionGuard.StartInfo.ArgumentList.Add($argument)
}
$started = $false
try {
    $started = $versionGuard.Start()
    if (!$started) { throw 'Cannot start the Word Format Rush version check.' }
    if ($versionGuard.StandardOutput.ReadLine() -ne 'WFR_READY') {
        $versionGuard.StandardInput.Close()
        $versionGuard.WaitForExit()
        throw "Word Format Rush stopped before reading the source. Version guard exit code $($versionGuard.ExitCode)."
    }

function Get-WordLocalPath([string]$Path, [string[]]$Extensions, [switch]$InputFile) {
    if ($Path -notmatch '^[a-z]:[\\/]' -or $Path.Substring(2) -match '[:*?"<>|]') {
        throw "Use a fully qualified local drive path: $Path"
    }
    $full = [IO.Path]::GetFullPath($Path)
    if ([IO.Path]::GetExtension($full) -notin $Extensions) { throw "Unsupported extension: $full" }
    if ($InputFile) {
        if (![IO.File]::Exists($full)) { throw "Input file missing or inaccessible: $full" }
    } else {
        if (Test-Path -LiteralPath $full) { throw "Refusing to overwrite: $full" }
        if (![IO.Directory]::Exists([IO.Path]::GetDirectoryName($full))) { throw "Missing output directory: $full" }
    }
    return $full
}
if ($Refresh -and !$Output) { throw '-Refresh requires a new -Output file.' }
$Source = Get-WordLocalPath $Source @('.doc','.docx') -InputFile
if ($Output) { $Output = Get-WordLocalPath $Output @('.doc','.docx') }
if ($Pdf) { $Pdf = Get-WordLocalPath $Pdf @('.pdf') }
if ($Receipt) {
    if (!$Output) { throw '-Receipt requires a new -Output file.' }
    $Receipt = Get-WordLocalPath $Receipt @('.json')
    $sourceHash = (Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash.ToLowerInvariant()
}
$sourceExt = [IO.Path]::GetExtension($Source)
$work = Join-Path ([IO.Path]::GetTempPath()) ('word-preview-' + [guid]::NewGuid().ToString('N'))
$copy = Join-Path $work ('input' + $sourceExt)
$preview = Join-Path $work 'proof.pdf'
$word = $doc = $null
$owned = $false
$created = $false
$settings = @{}
$changed = 0
$skipped = 0

function Open-WordCopy([string]$File, [bool]$ReadOnly) {
    # Supplying a non-empty invalid password avoids password dialogs.
    $pw = [guid]::NewGuid().ToString('N').Substring(0,14)
    $script:doc = $word.Documents.OpenNoRepairDialog($File,$false,$ReadOnly,$false,$pw,$pw,$true,$pw,$pw,0,0,$false,$false)
    if (!$doc) { throw 'Word refused to open the copy.' }
    $valid = if ($File -like '*.docx') { @(12,16,24) } else { @(0) }
    if ($doc.SaveFormat -notin $valid -or $doc.HasVBProject) { throw 'Rejected disguised, unsupported or macro-containing document.' }
    if ($doc.ProtectionType -ne -1 -or (!$ReadOnly -and $doc.ReadOnly)) { throw 'Word reports document protection or read-only access.' }
}

function Update-WordInternalFields {
    # Two passes resolve forward references after sequence numbers and TOC pagination.
    for ($pass=1; $pass -le 2; $pass++) {
        $doc.Repaginate()
        foreach ($start in $doc.StoryRanges) {
            for ($story=$start; $null -ne $story; $story=$story.NextStoryRange) {
                foreach ($field in $story.Fields) {
                    $code = $field.Code
                    if ($field.Locked -or $code.Fields.Count -or
                        $code.Text -notmatch '^\s*(REF|PAGEREF|NOTEREF|SEQ|PAGE|NUMPAGES|SECTION|SECTIONPAGES|STYLEREF|TOC)\b') {
                        if ($pass -eq 1) { $script:skipped++ }
                        continue
                    }
                    $ok = $field.Update()
                    if ($pass -eq 2) {
                        if (!$ok) { throw ('Word could not refresh: ' + $code.Text.Trim()) }
                        $script:changed++
                    }
                }
            }
        }
    }
}

$stage = 'Copy input (check for a lock or read permissions)'
try {
    $tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\')
    if ([IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($work)) -ne $tempRoot) { throw 'Invalid temp path.' }
    New-Item -Path $work -ItemType Directory | Out-Null
    $created = $true
    [IO.File]::Copy($Source,$copy)
    [IO.File]::SetAttributes($copy,[IO.FileAttributes]::Normal)
    if ($Receipt -and (Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash.ToLowerInvariant() -ne $sourceHash) { throw 'Source changed while copying.' }
    $stream = [IO.File]::OpenRead($copy)
    try {
        $bytes = New-Object byte[] 8
        [void]$stream.Read($bytes,0,8)
        $magic = [BitConverter]::ToString($bytes)
        $expected = if ($sourceExt -eq '.doc') { 'D0-CF-11-E0-A1-B1-1A-E1' } else { '50-4B-03-04-*' }
        if ($magic -notlike $expected) { throw 'Unsupported, mislabeled, or encrypted Word file.' }
    } finally { $stream.Dispose() }

    $stage = 'Start a new, private Microsoft Word instance'
    $prior = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $word = New-Object -ComObject Word.Application
    $new = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $prior })
    if (!$new.Count -or $word.Name -ne 'Microsoft Word' -or $word.Visible -or $word.Documents.Count) {
        throw 'Cannot confirm a dedicated Word process. Existing instances left alone.'
    }
    $owned = $true
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    # Word exposes these switches only through Options; restore prior values even on failure.
    $options = $word.Options
    foreach ($key in 'UpdateLinksAtOpen','UpdateLinksAtPrint','UpdateFieldsAtPrint') {
        if ($options.$key) { $settings[$key]=$true; $options.$key=$false }
    }

    $stage = 'Open private copy (check for protection, password, corruption or blocked content)'
    Open-WordCopy $copy (!$Output)
    if ($Refresh) {
        $stage = 'Refresh internal fields'
        Update-WordInternalFields
    }
    if ($Output) {
        $stage = 'Save working copy'
        $ext = [IO.Path]::GetExtension($Output)
        if ($sourceExt -eq $ext) {
            $result = $copy
            if ($Refresh) { $doc.Save() }
        } else {
            $result = Join-Path $work ('converted' + $ext)
            $format = if ($ext -eq '.doc') { 0 } else { 12 }
            $doc.SaveAs2($result,$format,$false,'',$false)
        }
        $doc.Close(0)
        $doc = $null
        $stage = 'Reopen saved Word file'
        Open-WordCopy $result $true
    }
    $stage = 'Repaginate and verify'
    $doc.Repaginate()
    $summary = [ordered]@{
        Source=$Source; Output=$Output; Pdf=$Pdf; Format=$doc.SaveFormat
        Pages=$doc.ComputeStatistics(2); Tables=$doc.Tables.Count; Equations=$doc.OMaths.Count
        InlineShapes=$doc.InlineShapes.Count; Shapes=$doc.Shapes.Count; Fields=$doc.Fields.Count
        Refreshed=$changed; Skipped=$skipped
    }
    if ($summary.Pages -lt 1) { throw 'Word reported no pages.' }
    if ($Pdf) {
        $stage = 'Export Word PDF'
        $doc.ExportAsFixedFormat($preview,17)
        if ((Get-Item -LiteralPath $preview).Length -lt 5) { throw 'Empty PDF.' }
    }
    $doc.Close(0)
    $doc = $null
    # The two-argument overload refuses to replace even if another process just created the path.
    $stage = 'Publish new files (check permissions, disk space and name collisions)'
    if ($Receipt) {
        $info = [ordered]@{
            schema='rush-word-1'
            source_sha256=$sourceHash
            output_sha256=(Get-FileHash -LiteralPath $result -Algorithm SHA256).Hash.ToLowerInvariant()
            output=$Output
            format=[int]$summary.Format
            refresh=[bool]$Refresh
            pages=[int]$summary.Pages
        }
        if ((Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash.ToLowerInvariant() -ne $sourceHash) { throw 'Source changed during conversion.' }
    }
    if ($Output) { [IO.File]::Move($result,$Output) }
    if ($Pdf) { [IO.File]::Move($preview,$Pdf) }
    if ($Receipt) {
        $metadata = Join-Path $work 'receipt.json'
        [IO.File]::WriteAllText($metadata,($info | ConvertTo-Json))
        [IO.File]::Move($metadata,$Receipt)
    }
    [pscustomobject]$summary
} catch {
    throw "$stage. $($_.Exception.Message)"
} finally {
    if ($owned) {
        if ($doc) { try { $doc.Close(0) } catch { Write-Warning $_ } }
        foreach ($key in $settings.Keys) {
            try { $options.$key=$settings[$key] } catch { Write-Warning "Restore failed: $key. $_" }
        }
        try { $word.Quit(0) } catch { Write-Warning $_ }
    }
    if ($word) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    if ($created -and (Split-Path -Leaf $work) -match '^word-preview-[a-f0-9]{32}$' -and (Test-Path -LiteralPath $work)) {
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction Continue
    }
}
} finally {
    if ($started) {
        $versionGuard.StandardInput.Close()
        $versionGuard.WaitForExit()
    }
    $versionGuard.Dispose()
}
