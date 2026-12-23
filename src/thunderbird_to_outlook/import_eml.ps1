<#
.SYNOPSIS
    Imports a folder of .eml files into an Outlook data file (.pst).

.DESCRIPTION
    Needs Windows and classic Outlook. The folder structure becomes the folder structure in
    Outlook. Imported files are remembered in ".outlook-import.txt" inside the source
    folder, so the script can be stopped and started again without creating duplicates.

    How it works: Outlook cannot create received mail directly. The script creates a
    PostItem, which works in every folder, and changes its MessageClass to IPM.Note, which
    makes it a normal mail.

.PARAMETER SourcePath
    Folder with .eml files.

.PARAMETER PstPath
    Outlook data file to import into. It is created when it does not exist.

.PARAMETER StoreName
    Use a data file that is already open in Outlook, by the name in the sidebar.

.PARAMETER Limit
    Stop after this many mails. Use a small number for a test.

.PARAMETER StopFile
    The import stops cleanly when this file appears. Used by the app.

.PARAMETER Json
    Write one JSON object per line instead of text. Used by the app.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File import_eml.ps1 -SourcePath D:\Mail -PstPath D:\Mail.pst -Limit 25
#>
# This file must stay plain ASCII: Windows PowerShell misreads other characters.
[CmdletBinding()]
param(
    [string]$SourcePath,
    [string]$PstPath,
    [string]$StoreName,
    [int]$Limit = 0,
    [string]$StopFile,
    [switch]$Json
)

$PropTag = 'http://schemas.microsoft.com/mapi/proptag/'
$StateName = '.outlook-import.txt'

# --- Helpers without Outlook (covered by tests) ---------------------------------------

function Read-EmlHeader {
    # The headers of a mail as a hashtable: lower case name -> first value.
    param([string]$Path)
    $headers = @{}
    $name = $null
    $reader = New-Object System.IO.StreamReader($Path, [System.Text.Encoding]::GetEncoding(28591))
    try {
        while ($null -ne ($line = $reader.ReadLine()) -and $line -ne '') {
            if ($line -match '^[ \t]') {
                if ($name) { $headers[$name] += ' ' + $line.Trim() }
            } elseif ($line -match '^([!-9;-~]+)[ \t]*:(.*)$') {
                $name = $Matches[1].ToLowerInvariant()
                $value = $Matches[2].Trim()
                if ($headers.ContainsKey($name)) { $name = $null } else { $headers[$name] = $value }
            } else {
                $name = $null
            }
        }
    } finally {
        $reader.Dispose()
    }
    return $headers
}

function ConvertTo-UtcDate {
    # "Tue, 3 Mar 2020 10:00:00 +0100 (CET)" -> DateTime in UTC, or nothing.
    param([string]$Text)
    $clean = ($Text -replace '\([^)]*\)', ' ' -replace '^\s*[A-Za-z]{2,9},?\s+(?=\d)', '').Trim()
    $clean = $clean -replace '\s+(GMT|UTC|UT|Z)$', ' +00:00'
    $clean = $clean -replace '([+-]\d{2})(\d{2})$', '$1:$2'
    $result = [DateTimeOffset]::MinValue
    $ok = [DateTimeOffset]::TryParse(
        $clean,
        [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::AssumeUniversal,
        [ref]$result
    )
    if ($ok -and $result.Year -gt 1970) { return $result.UtcDateTime }
}

function Split-AddressList {
    # Splits on commas and semicolons, but not inside quotes or <>.
    param([string]$Text)
    $pattern = '(?:"(?:\\.|[^"\\])*"|<[^>]*>|[^,;"<]|["<])+'
    foreach ($match in [regex]::Matches($Text, $pattern)) {
        $part = $match.Value.Trim()
        if ($part) { $part }
    }
}

function ConvertTo-Address {
    # 'Ann "A" <ann@x.org>' -> Name and Email.
    param([string]$Text)
    $name = ''
    $email = $Text.Trim()
    if ($Text -match '^(.*)<([^<>]*)>\s*$') {
        $name = $Matches[1].Trim().Trim('"').Trim()
        $email = $Matches[2].Trim()
    }
    if (-not $name) { $name = $email }
    return [pscustomobject]@{ Name = $name; Email = $email }
}

function Get-SafeName {
    param([string]$Name, [string]$Fallback)
    $clean = ($Name -replace '\.sbd$', '' -replace '[\\/:*?"<>|\[\]\x00-\x1f]', '_').Trim()
    if ($clean) { return $clean }
    return $Fallback
}

function Get-RelativePath {
    param([string]$Root, [string]$Path)
    return $Path.Substring($Root.TrimEnd('\', '/').Length).TrimStart('\', '/')
}

function Write-Event {
    param([hashtable]$Data)
    if ($Json) {
        [Console]::Out.WriteLine((ConvertTo-Json -Compress -InputObject $Data))
        return
    }
    switch ($Data.event) {
        'start' { Write-Host "$($Data.total) mails to import" }
        'folder' { Write-Host "Folder $($Data.name)" -ForegroundColor Cyan }
        'saved' { Write-Host "  + $($Data.name)" }
        'warning' { Write-Host "  ! $($Data.name): $($Data.reason)" -ForegroundColor Yellow }
        'failed' { Write-Host "  x $($Data.name): $($Data.reason)" -ForegroundColor Red }
        'error' { Write-Host $Data.reason -ForegroundColor Red }
        'end' { Write-Host "Done: $($Data.saved) imported, $($Data.failed) failed" }
    }
}

# --- Outlook ----------------------------------------------------------------------------

function Clear-ComObject {
    param([object[]]$Object)
    foreach ($o in $Object) {
        if ($null -ne $o -and [Runtime.InteropServices.Marshal]::IsComObject($o)) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o)
        }
    }
}

function Get-TargetRoot {
    param($Namespace, [string]$PstPath, [string]$StoreName)
    if ($StoreName) {
        foreach ($folder in $Namespace.Folders) {
            if ($folder.Name -eq $StoreName) { return $folder }
        }
        throw "Outlook has no data file called '$StoreName' in its sidebar."
    }
    $isNew = -not (Test-Path -LiteralPath $PstPath)
    if ($isNew) {
        [void](New-Item -ItemType Directory -Force -Path (Split-Path -Parent $PstPath))
    }
    $Namespace.AddStoreEx($PstPath, 3)  # 3 = Unicode data file
    foreach ($store in $Namespace.Stores) {
        if ($store.FilePath -eq $PstPath) {
            $root = $store.GetRootFolder()
            if ($isNew) {
                try { $root.Name = [IO.Path]::GetFileNameWithoutExtension($PstPath) } catch {
                    Write-Event @{ event = 'warning'; name = $PstPath; reason = 'could not set the name in the sidebar' }
                }
            }
            return $root
        }
    }
    throw "Outlook could not open the data file $PstPath."
}

function Get-SubFolder {
    param($Parent, [string]$Name)
    foreach ($folder in $Parent.Folders) {
        if ($folder.Name -eq $Name) { return $folder }
    }
    return $Parent.Folders.Add($Name)
}

function Set-MapiProperty {
    # Returns $true when Outlook accepted the value.
    param($Item, [string]$Tag, $Value)
    try {
        $Item.PropertyAccessor.SetProperty($PropTag + $Tag, $Value)
        return $true
    } catch {
        return $false
    }
}

function Add-Recipient {
    # PostItems have no recipients, so the saved item is opened again as a mail first.
    param($Namespace, $Folder, [string]$EntryId, $Cdo)
    $mail = $Namespace.GetItemFromID($EntryId, $Folder.StoreID)
    try {
        $added = 0
        foreach ($field in @(@('To', 1), @('CC', 2), @('BCC', 3))) {
            foreach ($address in (Split-AddressList $Cdo.($field[0]))) {
                $recipient = $mail.Recipients.Add($address)
                $recipient.Type = $field[1]
                $added++
                Clear-ComObject $recipient
            }
        }
        if ($added) { $mail.Save() }
    } finally {
        Clear-ComObject $mail
    }
}

function Import-Mail {
    # Imports one file and returns a list of details that could not be copied.
    param($Namespace, $Folder, [string]$Path, [string]$WorkDir)
    $warnings = @()
    $stream = $null; $cdo = $null; $item = $null
    $copy = Join-Path $WorkDir 'mail.eml'
    try {
        Copy-Item -LiteralPath $Path -Destination $copy -Force -ErrorAction Stop
        $headers = Read-EmlHeader $copy

        $stream = New-Object -ComObject 'ADODB.Stream'
        $stream.Type = 1  # binary
        $stream.Open()
        $stream.LoadFromFile($copy)
        $cdo = New-Object -ComObject 'CDO.Message'
        $cdo.DataSource.OpenObject($stream, '_Stream')

        $item = $Folder.Items.Add(6)  # 6 = PostItem
        $item.MessageClass = 'IPM.Note'
        $item.Subject = [string]$cdo.Subject
        if ($cdo.HTMLBody) { $item.HTMLBody = $cdo.HTMLBody } else { $item.Body = [string]$cdo.TextBody }

        $date = if ($headers['date']) { ConvertTo-UtcDate $headers['date'] }
        if ($date) {
            $sent = Set-MapiProperty $item '0x00390040' $date      # sent
            $received = Set-MapiProperty $item '0x0E060040' $date  # received
            if (-not ($sent -and $received)) { $warnings += 'date' }
        } else {
            $warnings += 'date'
        }

        if ($cdo.From) {
            $from = ConvertTo-Address (@(Split-AddressList $cdo.From)[0])
            $ok = $true
            # sender, then "sent representing": Outlook shows the second one in lists
            foreach ($p in @(
                    @('0x0C1E001F', 'SMTP'), @('0x0C1A001F', $from.Name), @('0x0C1F001F', $from.Email),
                    @('0x0064001F', 'SMTP'), @('0x0042001F', $from.Name), @('0x0065001F', $from.Email))) {
                $ok = (Set-MapiProperty $item $p[0] $p[1]) -and $ok
            }
            if (-not $ok) { $warnings += 'sender' }
        }

        $n = 0
        foreach ($attachment in $cdo.Attachments) {
            $n++
            $fallback = if ($attachment.ContentMediaType -eq 'message/rfc822') { "message $n.eml" } else { "attachment $n" }
            $name = Get-SafeName $attachment.FileName $fallback
            $dir = Join-Path $WorkDir "a$n"
            try {
                [void](New-Item -ItemType Directory -Path $dir -Force)
                $file = Join-Path $dir $name
                $attachment.SaveToFile($file)
                [void]$item.Attachments.Add($file)
            } catch {
                $warnings += "attachment $name"
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        # Must happen before the first save: read, and not a draft.
        if (-not (Set-MapiProperty $item '0x0E070003' 1)) { $warnings += 'read mark' }
        $item.Save()

        try {
            Add-Recipient $Namespace $Folder $item.EntryID $cdo
        } catch {
            $warnings += 'recipients'
        }
    } finally {
        if ($stream -and $stream.State) { $stream.Close() }
        Clear-ComObject $item, $cdo, $stream
        Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue
    }
    return $warnings
}

function Invoke-Import {
    if (-not ($SourcePath -and (Test-Path -LiteralPath $SourcePath -PathType Container))) {
        throw 'The folder with .eml files does not exist.'
    }
    if (-not ($PstPath -or $StoreName)) { throw 'Give -PstPath or -StoreName.' }
    $root = (Resolve-Path -LiteralPath $SourcePath).ProviderPath
    if ($PstPath) {
        $PstPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($PstPath)
    }

    try {
        $outlook = New-Object -ComObject Outlook.Application
    } catch {
        throw 'Classic Outlook did not start. The new Outlook app cannot be used for this.'
    }
    $namespace = $outlook.GetNamespace('MAPI')
    $target = Get-TargetRoot $namespace $PstPath $StoreName

    # The state is kept per data file: importing into another one starts from zero.
    $key = if ($PstPath) { $PstPath } else { $StoreName }
    $stateFile = Join-Path $root $StateName
    $imported = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    if (Test-Path -LiteralPath $stateFile) {
        foreach ($line in [IO.File]::ReadAllLines($stateFile)) { [void]$imported.Add($line) }
    }

    $todo = @(Get-ChildItem -LiteralPath $root -Recurse -File -Filter '*.eml' |
            Where-Object { -not $imported.Contains("$key`t$(Get-RelativePath $root $_.FullName)") } |
            Sort-Object DirectoryName, Name)
    $skipped = @($imported | Where-Object { $_.StartsWith("$key`t") }).Count
    if ($Limit -gt 0) { $todo = @($todo | Select-Object -First $Limit) }
    Write-Event @{ event = 'start'; total = $todo.Count; skipped = $skipped }

    # Mail is private: work in a folder of this user, not in a shared one.
    $workDir = Join-Path ([IO.Path]::GetTempPath()) ('outlook-import-' + [guid]::NewGuid())
    [void](New-Item -ItemType Directory -Path $workDir)
    # Keeps the computer awake while this process runs.
    Add-Type -Namespace OutlookImport -Name Power -MemberDefinition '[DllImport("kernel32.dll")] public static extern uint SetThreadExecutionState(uint flags);'
    [void][OutlookImport.Power]::SetThreadExecutionState([uint32]2147483649)

    $saved = 0; $failed = 0; $currentDir = $null; $folder = $null
    try {
        foreach ($file in $todo) {
            if ($StopFile -and (Test-Path -LiteralPath $StopFile)) { break }
            $relative = Get-RelativePath $root $file.FullName
            try {
                if ($file.DirectoryName -ne $currentDir) {
                    $folder = $target
                    $relativeDir = Get-RelativePath $root $file.DirectoryName
                    foreach ($part in ($relativeDir -split '[\\/]' | Where-Object { $_ })) {
                        $folder = Get-SubFolder $folder (Get-SafeName $part 'Folder')
                    }
                    $currentDir = $file.DirectoryName
                    Write-Event @{ event = 'folder'; name = $relativeDir }
                }
                $warnings = @(Import-Mail $namespace $folder $file.FullName $workDir)
                [IO.File]::AppendAllText($stateFile, "$key`t$relative`r`n")
                $saved++
                Write-Event @{ event = 'saved'; name = $relative }
                if ($warnings) {
                    Write-Event @{ event = 'warning'; name = $relative; reason = 'imported, but not copied: ' + ($warnings -join ', ') }
                }
            } catch {
                $failed++
                $currentDir = $null
                Write-Event @{ event = 'failed'; name = $relative; reason = $_.Exception.Message }
            }
            if ((($saved + $failed) % 100) -eq 0) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
        }
    } finally {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    Write-Event @{ event = 'end'; saved = $saved; failed = $failed }
}

if ($MyInvocation.InvocationName -ne '.') {
    if ($Json) { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) }
    try {
        Invoke-Import
    } catch {
        Write-Event @{ event = 'error'; reason = $_.Exception.Message }
        exit 1
    }
}
