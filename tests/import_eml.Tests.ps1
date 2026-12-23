BeforeAll {
    . (Join-Path $PSScriptRoot '../src/thunderbird_to_outlook/import_eml.ps1')
}

Describe 'Read-EmlHeader' {
    It 'unfolds lines, keeps the first value and stops at the body' {
        $file = Join-Path $TestDrive 'a.eml'
        [IO.File]::WriteAllText($file, "Subject: one`r`n two`r`nTo: a@x.org`r`nTo: b@x.org`r`n`r`nDate: body`r`n")
        $headers = Read-EmlHeader $file
        $headers['subject'] | Should -Be 'one two'
        $headers['to'] | Should -Be 'a@x.org'
        $headers.ContainsKey('date') | Should -BeFalse
    }
}

Describe 'ConvertTo-UtcDate' {
    It 'reads <Text>' -ForEach @(
        @{ Text = 'Tue, 3 Mar 2020 10:00:00 +0100'; Expected = '2020-03-03 09:00:00' }
        @{ Text = 'Tue, 03 Mar 2020 10:00:00 -0500 (EST)'; Expected = '2020-03-03 15:00:00' }
        @{ Text = '3 Mar 2020 10:00:00 GMT'; Expected = '2020-03-03 10:00:00' }
        @{ Text = 'Wed, 31 Dec 2025 23:30 -0000'; Expected = '2025-12-31 23:30:00' }
    ) {
        $date = ConvertTo-UtcDate $Text
        $date.Kind | Should -Be 'Utc'
        $date.ToString('yyyy-MM-dd HH:mm:ss') | Should -Be $Expected
    }
    It 'returns nothing for nonsense' {
        ConvertTo-UtcDate 'yesterday' | Should -BeNullOrEmpty
        ConvertTo-UtcDate '' | Should -BeNullOrEmpty
    }
}

Describe 'Addresses' {
    It 'splits only between addresses' {
        $list = @(Split-AddressList '"Doe, Ann" <ann@x.org>, bob@x.org; Carl <c@x.org>')
        $list | Should -Be @('"Doe, Ann" <ann@x.org>', 'bob@x.org', 'Carl <c@x.org>')
        @(Split-AddressList '').Count | Should -Be 0
    }
    It 'separates name and address' {
        $a = ConvertTo-Address '"Doe, Ann" <ann@x.org>'
        $a.Name | Should -Be 'Doe, Ann'
        $a.Email | Should -Be 'ann@x.org'
        (ConvertTo-Address 'bob@x.org').Name | Should -Be 'bob@x.org'
    }
}

Describe 'Get-SafeName' {
    It 'cleans <Name>' -ForEach @(
        @{ Name = 'Work.sbd'; Expected = 'Work' }
        @{ Name = 'a/b:c'; Expected = 'a_b_c' }
        @{ Name = '  '; Expected = 'x' }
    ) {
        Get-SafeName $Name 'x' | Should -Be $Expected
    }
}

Describe 'Get-RelativePath' {
    It 'removes the root' {
        Get-RelativePath 'C:\mail\' 'C:\mail\Inbox\a.eml' | Should -Be 'Inbox\a.eml'
        Get-RelativePath 'C:\mail' 'C:\mail' | Should -Be ''
    }
}

# Real Windows mail parser (CDO), fake Outlook.
Describe 'Invoke-Import' -Skip:($PSVersionTable.PSEdition -eq 'Core') {
    BeforeAll {
        Add-Type -Path (Join-Path $PSScriptRoot 'FakeOutlook.cs')
        $lines = @(
            'From: =?utf-8?Q?Ren=C3=A9?= <rene@x.org>'
            'To: "Doe, Ann" <ann@x.org>, bob@x.org'
            'Cc: carl@x.org'
            'Subject: =?utf-8?Q?Caf=C3=A9?='
            'Date: Tue, 3 Mar 2020 10:00:00 +0100'
            'MIME-Version: 1.0'
            'Content-Type: multipart/mixed; boundary="b"'
            ''
            '--b'
            'Content-Type: text/plain; charset=utf-8'
            ''
            'Hello'
            '--b'
            'Content-Type: application/octet-stream; name="n.txt"'
            'Content-Disposition: attachment; filename="n.txt"'
            'Content-Transfer-Encoding: base64'
            ''
            'YXR0YWNoZWQ='
            '--b--'
            ''
        )
        $SourcePath = Join-Path $TestDrive 'mail [1]'
        foreach ($name in 'Inbox/Work', 'Sent') {
            $dir = Join-Path $SourcePath $name
            [void][IO.Directory]::CreateDirectory($dir)
            [IO.File]::WriteAllText((Join-Path $dir 'a.eml'), ($lines -join "`r`n"))
        }
        $PstPath = Join-Path $TestDrive 'New\Archive.pst'
        $outlook = New-Object FakeOutlook
        Mock New-Object { $outlook } -ParameterFilter { $ComObject -eq 'Outlook.Application' }
        $script:events = New-Object System.Collections.ArrayList
        Mock Write-Event { [void]$script:events.Add($Data) }
    }

    It 'imports every detail of a mail' {
        Invoke-Import
        $root = $outlook.Session.Stores.All[0].Root
        $root.Name | Should -Be 'Archive'
        @($root.Folders | ForEach-Object { $_.Name }) | Should -Be @('Inbox', 'Sent')
        $mail = $root.Folders.All[0].Folders.All[0].Items.All[0]
        $mail.MessageClass | Should -Be 'IPM.Note'
        $mail.Subject | Should -Be ('Caf' + [char]0xE9)
        "$($mail.Body)$($mail.HTMLBody)" | Should -Match 'Hello'
        @($mail.Attachments) | Should -Be @('n.txt=attached')
        @($mail.Recipients | ForEach-Object { "$($_.Type) $($_.Name)" }) -join '|' |
            Should -Match '^1 "?Doe, Ann"? <ann@x.org>\|1 .*bob@x.org.*\|2 .*carl@x.org'
        $values = $mail.PropertyAccessor.Values
        $values['0x0C1A001F'] | Should -Be ('Ren' + [char]0xE9)
        $values['0x0C1F001F'] | Should -Be 'rene@x.org'
        $values['0x00390040'].ToString('HH:mm') | Should -Be '09:00'
        $events[-1].saved | Should -Be 2
        @($events | Where-Object { $_.event -in 'warning', 'failed' }).Count | Should -Be 0
    }

    It 'does not import anything twice' {
        $events.Clear()
        Invoke-Import
        $events[0].total | Should -Be 0
        $events[0].skipped | Should -Be 2
    }

    It 'explains a wrong data file name' {
        $StoreName = 'Missing'
        { Invoke-Import } | Should -Throw '*no data file called*'
    }
}
