param(
    [Parameter(Mandatory = $true)]
    [string] $Left,

    [Parameter(Mandatory = $true)]
    [string] $Right,

    [Parameter(Mandatory = $true)]
    [string] $Output
)

$ErrorActionPreference = "Stop"

function Resolve-WordInput {
    param([string] $Path)

    $file = Get-Item -LiteralPath $Path -Force
    if ($file -isnot [System.IO.FileInfo] -or $file.Extension -notin ".doc", ".docx") {
        throw "Expected an existing .doc or .docx file at '$Path'."
    }
    $file.FullName
}

function Test-WordDocumentRevisions {
    param($Document)

    $revisions = $Document.Revisions
    try {
        return $revisions.Count -gt 0
    }
    finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($revisions)
    }
}

$leftPath = Resolve-WordInput $Left
$rightPath = Resolve-WordInput $Right
$outputProvider = $null
$outputDrive = $null
$outputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath(
    $Output, [ref]$outputProvider, [ref]$outputDrive
)
if ($outputProvider.Name -ne "FileSystem" -or [System.IO.Path]::GetExtension($outputPath) -ne ".docx") {
    throw "Output must be a .docx file on the filesystem."
}
$outputDirectory = [System.IO.Path]::GetDirectoryName($outputPath)
if (-not (Test-Path -LiteralPath $outputDirectory -PathType Container)) {
    throw "Output folder '$outputDirectory' does not exist."
}
if (Test-Path -LiteralPath $outputPath) {
    throw "Output path '$outputPath' already exists. Choose a new filename."
}

# Save beside the destination so the final move can reject an existing file.
$stagedPath = Join-Path $outputDirectory ("word-compare-{0}.docx" -f [guid]::NewGuid().ToString("N"))
$word = $null
$documents = $null
$original = $null
$revised = $null
$comparison = $null
$ownsWord = $false

try {
    try {
        $existingWordIds = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
        $word = New-Object -ComObject Word.Application
        $newWord = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.Id -notin $existingWordIds })
        $documents = $word.Documents
        if ($newWord.Count -ne 1 -or $word.Visible -or $documents.Count -ne 0) {
            throw "Could not verify a separate, empty Word instance for the comparison."
        }
        $ownsWord = $true
        $word.DisplayAlerts = 0 # wdAlertsNone
        $word.AutomationSecurity = 3 # msoAutomationSecurityForceDisable

        # Open read-only without adding either input to Recent Files.
        $original = $documents.Open($leftPath, $false, $true, $false)
        $revised = $documents.Open($rightPath, $false, $true, $false)

        if ((Test-WordDocumentRevisions $original) -or (Test-WordDocumentRevisions $revised)) {
            Write-Warning "Word accepts existing tracked changes in memory before comparing the documents."
        }

        # Use Word's default comparison options and suppress comparison dialogs.
        $wdCompareDestinationNew = 2
        $wdGranularityWordLevel = 1
        $comparison = $word.CompareDocuments(
            $original, $revised, $wdCompareDestinationNew, $wdGranularityWordLevel,
            $true, $true, $true, $true, $true, $true, $true, $true, $true, $true,
            $word.UserName, $true
        )
        $wdFormatDocumentDefault = 16 # DOCX
        $comparison.SaveAs2($stagedPath, $wdFormatDocumentDefault, $false, "", $false)
    }
    finally {
        if ($ownsWord) {
            try {
                $documents.Close(0) # wdDoNotSaveChanges
            }
            catch {
                Write-Warning "Could not close the comparison documents. $($_.Exception.Message)"
            }
        }
        foreach ($comObject in @($comparison, $revised, $original, $documents)) {
            if ($null -ne $comObject) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($comObject)
            }
        }
        if ($ownsWord) {
            try {
                $word.Quit(0)
            }
            catch {
                Write-Warning "Could not close the Word comparison instance. $($_.Exception.Message)"
            }
        }
        if ($null -ne $word) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
        }
    }
    [System.IO.File]::Move($stagedPath, $outputPath)
    Write-Output $outputPath
}
finally {
    if ([System.IO.File]::Exists($stagedPath)) {
        [System.IO.File]::Delete($stagedPath)
    }
}
