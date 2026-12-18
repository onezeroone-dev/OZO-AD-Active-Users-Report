# Runs the script in this session against fake modules and checks what it reports, logs and returns.
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification = 'The fake modules and the tests share one fake domain; it is removed in AfterAll.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseDeclaredVarsMoreThanAssignments', '', Justification = 'Pester shares variables between BeforeAll and It.')]
Param ()

BeforeAll {
    . (Join-Path -Path $PSScriptRoot -ChildPath "..\Support\OZOTestSupport.ps1")
    Initialize-OZOTest
    $script:ReportName = "20261213120000-CONTOSO-OZO-AD-Active-Users-Report.xlsx"
    $script:Columns = @("Surname", "GivenName", "SamAccountName", "PasswordLastSet", "Days Since Password Last Set", "Password Expiration Date", "Title", "Office", "Department")
    # Get-LogText function; returns the messages logged at one level, joined by new lines
    Function Get-LogText ($Run, [String]$Level) {
        @($Run.Log | Where-Object { $_.Level -eq $Level } | ForEach-Object { $_.Message }) -join "`n"
    }
}

AfterAll {
    Remove-OZOTest
}

Describe "Safeguards" {
    BeforeEach {
        Reset-OZOTestState
    }
    It "refuses to run the script when a command isn't the fake" {
        Remove-Module -Name OZOAD -Force
        Try {
            { Assert-OZOTestSafe } | Should -Throw "*Get-OZOADUsers is not the fake command*"
        } Finally {
            Import-Module -Name (Join-Path -Path $script:ModuleRoot -ChildPath "OZOAD\OZOAD.psd1") -Global -Force
        }
    }
    It "has fake Export-Excel refuse a path outside the test folder" {
        { "x" | Export-Excel -Path (Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath "ozo-outside.xlsx") } | Should -Throw "*outside the test folder*"
        { "x" | Export-Excel -Path "relative.xlsx" } | Should -Throw "*isn't fully qualified*"
    }
}

Describe "Report" {
    BeforeEach {
        Reset-OZOTestState
    }
    It "writes one workbook named for the date, time and domain, and leaves the exit code unchanged" {
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        @($Run.Files | ForEach-Object { $_.Name }) | Should -Be @($script:ReportName)
        $Run.ExitCode | Should -Be 42
    }
    It "asks the domain once, and gets the enabled users with the report's properties" {
        $Run = Invoke-OZOScript
        @($Run.Calls | Where-Object { $_.Command -eq "Get-ADDomain" }).Count | Should -Be 1
        $Get = @($Run.Calls | Where-Object { $_.Command -eq "Get-OZOADUsers" })
        $Get.Count | Should -Be 1
        $Get[0].Parameters["Enabled"].IsPresent | Should -BeTrue
        @($Get[0].Parameters["UserProperties"]) -join "," | Should -Be "Department,GivenName,msDS-UserPasswordExpiryTimeComputed,Office,PasswordLastSet,SAMAccountName,Surname,Title"
    }
    It "keeps the columns and their order" {
        $Run = Invoke-OZOScript
        $Run.Rows.Count | Should -BeGreaterThan 0
        @($Run.Rows[0].PSObject.Properties.Name) | Should -Be $script:Columns
    }
    It "writes one row for each enabled user, with their values" {
        $Run = Invoke-OZOScript
        $Run.Rows.Count | Should -Be 2
        $Row = @($Run.Rows | Where-Object { $_.SamAccountName -eq "jchen" })[0]
        $Row.Surname | Should -Be "Chen"
        $Row.GivenName | Should -Be "Jo"
        $Row.PasswordLastSet | Should -BeOfType [DateTime]
        $Row."Days Since Password Last Set" | Should -Be 40
        $Row."Password Expiration Date" | Should -Be (Get-Date -Year 2027 -Month 3 -Day 1 -Hour 9 -Minute 0 -Second 0 -Millisecond 0)
        $Row.Title | Should -Be "Analyst"
        $Row.Office | Should -Be "Denver"
        $Row.Department | Should -Be "IT"
        @($Run.Rows | Where-Object { $_.SamAccountName -eq "old" }).Count | Should -Be 0
    }
    It "leaves the dates empty, without an error record, for a password that was never set" {
        $global:OZOTestState.Users = @((New-OZOTestUser -SamAccountName "new" -GivenName "N" -Surname "U" -PwdDaysAgo $null -ExpiryFileTime "0"))
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        $Run.Rows.Count | Should -Be 1
        $Run.Rows[0].PasswordLastSet | Should -BeNullOrEmpty
        $Run.Rows[0]."Days Since Password Last Set" | Should -BeNullOrEmpty
        $Run.Rows[0]."Password Expiration Date" | Should -BeNullOrEmpty
        @($Run.NewErrors) | Should -BeNullOrEmpty
    }
    It "leaves the expiration date empty, without an error record, when <Label>" -ForEach @(
        @{ Label = "the password never expires"; FileTime = [String][Int64]::MaxValue }
        @{ Label = "the password must be changed at next logon"; FileTime = "0" }
        @{ Label = "the attribute is empty"; FileTime = $null }
        @{ Label = "the value is beyond the last valid date"; FileTime = [String]([Int64]::MaxValue - 1) }
    ) {
        $global:OZOTestState.Users = @((New-OZOTestUser -SamAccountName "svc" -GivenName "S" -Surname "Account" -ExpiryFileTime $FileTime))
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        $Run.Rows.Count | Should -Be 1
        $Run.Rows[0]."Password Expiration Date" | Should -BeNullOrEmpty
        $Run.Rows[0]."Days Since Password Last Set" | Should -Be 10
        @($Run.NewErrors) | Should -BeNullOrEmpty
    }
    It "reads OZOAD 1.0.0, which writes <Label> as one object" -ForEach @(
        @{ Label = "all users"; Count = 2 }
        @{ Label = "a single user"; Count = 1 }
    ) {
        $global:OZOTestState.UsersMode = "SingleArray"
        If ($Count -eq 1) { $global:OZOTestState.Users = @($global:OZOTestState.Users[0]) }
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        $Run.Rows.Count | Should -Be $Count
        @($Run.Rows | ForEach-Object { $_.SamAccountName }) | Should -Not -Contain $null
    }
    It "warns, writes no workbook and leaves the exit code unchanged when no user is enabled (OZOAD <Mode>)" -ForEach @(
        @{ Mode = "Enumerate" }
        @{ Mode = "SingleArray" }
    ) {
        $global:OZOTestState.UsersMode = $Mode
        $global:OZOTestState.Users = @((New-OZOTestUser -SamAccountName "old" -GivenName "Ex" -Surname "Employee" -Enabled $false))
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        $Run.Files.Count | Should -Be 0
        @($Run.Calls | Where-Object { $_.Command -eq "Export-Excel" }).Count | Should -Be 0
        Get-LogText $Run "Warning" | Should -Be "No enabled users were found, so no report was written."
        Get-LogText $Run "Error" | Should -BeNullOrEmpty
        $Run.ExitCode | Should -Be 42
    }
    It "logs the start, the workbook's path and the end" {
        $Run = Invoke-OZOScript
        @($Run.Log | ForEach-Object { $_.Level + ": " + $_.Message }) | Should -Be @(
            "Information: Process starting.",
            ("Information: Export Complete. Please see " + (Join-Path -Path $Run.Folder -ChildPath $script:ReportName) + "."),
            "Information: Process complete."
        )
    }
    It "writes nothing to the pipeline" {
        (Invoke-OZOScript).Output.Count | Should -Be 0
        $global:OZOTestState.Failures["Get-ADDomain"] = "down"
        (Invoke-OZOScript).Output.Count | Should -Be 0
    }
    It "writes to the current location by default" {
        $Folder = New-OZOTestFolder
        Push-Location -LiteralPath $Folder
        Try {
            $Run = Invoke-OZOScript -NoOutDir
        } Finally {
            Pop-Location
        }
        $Run.Crash | Should -BeNullOrEmpty
        Test-Path -LiteralPath (Join-Path -Path $Folder -ChildPath $script:ReportName) -PathType Leaf | Should -BeTrue
    }
    It "resolves a relative OutDir against the PowerShell location, and gives Export-Excel a full path" {
        $Folder = New-OZOTestFolder
        $null = New-Item -ItemType Directory -Path (Join-Path -Path $Folder -ChildPath "sub")
        Push-Location -LiteralPath $Folder
        Try {
            $Run = Invoke-OZOScript -Arguments @{ OutDir = "sub" }
        } Finally {
            Pop-Location
        }
        $Run.Crash | Should -BeNullOrEmpty
        $Export = @($Run.Calls | Where-Object { $_.Command -eq "Export-Excel" })
        $Export.Count | Should -Be 1
        $Export[0].Target | Should -Be (Join-Path -Path $Folder -ChildPath ("sub\" + $script:ReportName))
    }
    It "takes brackets in OutDir literally" {
        $Folder = Join-Path -Path (New-OZOTestFolder) -ChildPath "Reports [1]"
        $null = New-Item -ItemType Directory -Path $Folder
        $Run = Invoke-OZOScript -Arguments @{ OutDir = $Folder }
        $Run.Crash | Should -BeNullOrEmpty
        $Run.ExitCode | Should -Be 42
        [System.IO.File]::Exists((Join-Path -Path $Folder -ChildPath $script:ReportName)) | Should -BeTrue
    }
    It "leaves no probe file behind in OutDir" {
        $Run = Invoke-OZOScript
        @($Run.Files | ForEach-Object { $_.Name }) | Should -Be @($script:ReportName)
    }
    It "turns off hyperlink conversion for every column (CWE-1236)" {
        $global:OZOTestState.Users[0].Office = "https://example.invalid/"
        $Run = Invoke-OZOScript
        $Export = @($Run.Calls | Where-Object { $_.Command -eq "Export-Excel" })
        $Export.Count | Should -Be 1
        @($Export[0].Parameters["NoHyperLinkConversion"]) | Should -Be @("*")
        @($Run.Rows | Where-Object { $_.SamAccountName -eq "mmartinez" })[0].Office | Should -BeExactly "https://example.invalid/"
    }
    It "wraps text starting with '<Start>' before Export-Excel, which writes it as a text cell with the same visible text (CWE-1236)" -ForEach @(
        @{ Start = "="; Text = '=HYPERLINK("https://example.invalid/","Denver - see floor plan")' }
        @{ Start = "+"; Text = "+1+1" }
        @{ Start = "+"; Text = "+5" }
        @{ Start = "-"; Text = "-1+1" }
        @{ Start = "-"; Text = "-5" }
        @{ Start = "@"; Text = "@SUM(1,1)" }
    ) {
        $User = New-OZOTestUser -SamAccountName "mallory" -GivenName $Text -Surname $Text
        $User.Title = $Text
        $User.Office = $Text
        $User.Department = $Text
        $global:OZOTestState.Users = @($User)
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        $Run.Rows.Count | Should -Be 1
        ForEach ($Column in @("Surname", "GivenName", "Title", "Office", "Department")) {
            $Run.Rows[0].$Column | Should -BeOfType [String]
            $Run.Rows[0].$Column | Should -BeExactly $Text
            # ImportExcel 7.8.10 only turns = into a formula, so for + - and @ text the cell alone can't show the wrapping; Export-Excel must receive something other than a string
            $Run.InputTypes[0].$Column | Should -Not -BeNullOrEmpty
            $Run.InputTypes[0].$Column | Should -Not -Be "System.String"
        }
        $Run.Rows[0].SamAccountName | Should -BeExactly "mallory"
        @($Run.Rows[0].PSObject.Properties.Name) | Should -Be $script:Columns
    }
    It "[1.1.1] also wraps text starting with a <Label>, which ConvertTo-OZOExcelLiteral guards, so number-like text stays text" -ForEach @(
        @{ Label = "tab"; Text = "`t5" }
        @{ Label = "carriage return"; Text = "`r5" }
    ) {
        $global:OZOTestState.Users[0].Office = $Text
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        $Index = [Array]::IndexOf(@($Run.Rows | ForEach-Object { $_.SamAccountName }), "mmartinez")
        $Run.InputTypes[$Index].Office | Should -Be "System.Text.StringBuilder"
        $Run.Rows[$Index].Office | Should -BeOfType [String]
        $Run.Rows[$Index].Office | Should -BeExactly $Text
    }
    It "has fake Export-Excel write cells as ImportExcel 7.8.10 does, so the tests above can fail" {
        $null = [PSCustomObject]@{ A = "=1+1"; B = "-5"; C = "https://example.invalid/"; D = [System.Text.StringBuilder]::new("=1+1"); E = "Denver" } | Export-Excel -Path (Join-Path -Path (New-OZOTestFolder) -ChildPath "fake.xlsx")
        $Cells = $global:OZOTestState.Rows[0]
        $Cells.A.Formula | Should -BeExactly "1+1"
        $Cells.B | Should -Be -5
        $Cells.B | Should -BeOfType [Double]
        $Cells.C.Hyperlink | Should -BeExactly "https://example.invalid/"
        $Cells.D | Should -BeExactly "=1+1"
        $Cells.E | Should -BeExactly "Denver"
    }
    It "leaves ordinary text, dates and numbers unchanged" {
        $global:OZOTestState.Users[1].Office = "Denver = HQ - 2nd floor"
        $Run = Invoke-OZOScript
        $Row = @($Run.Rows | Where-Object { $_.SamAccountName -eq "jchen" })[0]
        $Row.Office | Should -BeExactly "Denver = HQ - 2nd floor"
        $Run.InputTypes[1].Office | Should -Be "System.String"
        $Row.PasswordLastSet | Should -BeOfType [DateTime]
        $Row."Days Since Password Last Set" | Should -Be 40
        $Row."Password Expiration Date" | Should -BeOfType [DateTime]
    }
    It "passes number-like ordinary text to Export-Excel as a string, so it is written as a number as before" {
        $global:OZOTestState.Users[0].Office = "12345"
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        $Index = [Array]::IndexOf(@($Run.Rows | ForEach-Object { $_.SamAccountName }), "mmartinez")
        $Run.InputTypes[$Index].Office | Should -Be "System.String"
        $Run.Rows[$Index].Office | Should -BeOfType [Double]
        $Run.Rows[$Index].Office | Should -Be 12345
    }
    It "keeps a negative day count a number when PasswordLastSet is in the future" {
        $global:OZOTestState.Users = @((New-OZOTestUser -SamAccountName "skew" -GivenName "Clock" -Surname "Skew" -PwdDaysAgo -3))
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        $Run.Rows.Count | Should -Be 1
        # The fake sets PasswordLastSet 3 days less 1 hour ahead, which is -2 whole days
        $Run.InputTypes[0]."Days Since Password Last Set" | Should -Be "System.Int32"
        $Run.Rows[0]."Days Since Password Last Set" | Should -BeOfType [Int]
        $Run.Rows[0]."Days Since Password Last Set" | Should -Be -2
    }
}

Describe "WhatIf" {
    BeforeEach {
        Reset-OZOTestState
    }
    It "runs the checks and reads the users, but writes no workbook" {
        $Run = Invoke-OZOScript -Arguments @{ WhatIf = $true }
        $Run.Crash | Should -BeNullOrEmpty
        @($Run.Calls | Where-Object { $_.Command -eq "Get-OZOADUsers" }).Count | Should -Be 1
        @($Run.Calls | Where-Object { $_.Command -eq "Export-Excel" }).Count | Should -Be 0
        $Run.Files.Count | Should -Be 0
        Get-LogText $Run "Error" | Should -BeNullOrEmpty
        $Run.ExitCode | Should -Be 42
    }
    It "writes the workbook without -WhatIf, so the test above can fail" {
        $Run = Invoke-OZOScript -Arguments @{ WhatIf = $false }
        $Run.Files.Count | Should -Be 1
    }
    It "still fails when the output folder doesn't exist" {
        $Run = Invoke-OZOScript -Arguments @{ WhatIf = $true; OutDir = "TestDrive:\no-such-folder" }
        $Run.ExitCode | Should -Be 1
    }
}

Describe "Failures" {
    BeforeEach {
        Reset-OZOTestState
    }
    It "logs an error, asks the domain only once, doesn't crash and exits with 1 when the domain can't be reached" {
        $global:OZOTestState.Failures["Get-ADDomain"] = "Unable to find a default server with Active Directory Web Services running."
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        @($Run.Calls | Where-Object { $_.Command -eq "Get-ADDomain" }).Count | Should -Be 1
        $Errors = Get-LogText $Run "Error"
        $Errors | Should -Match ([Regex]::Escape("Unable to obtain AD domain information. Error message is: Unable to find a default server"))
        $Errors | Should -Match "Environment does not validate\."
        @($Run.Calls | Where-Object { $_.Command -eq "Get-OZOADUsers" }).Count | Should -Be 0
        $Run.Files.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
        @($Run.Log)[-1].Message | Should -Be "Process complete."
    }
    It "logs that OutDir does not exist or is not writable, doesn't crash and exits with 1, when it <Label>" -ForEach @(
        @{ Label = "doesn't exist"; Kind = "missing" }
        @{ Label = "is a file"; Kind = "file" }
        @{ Label = "isn't in the file system"; Kind = "registry" }
        @{ Label = "is empty"; Kind = "empty" }
    ) {
        $Base = New-OZOTestFolder
        $Target = Switch ($Kind) {
            "missing"  { Join-Path -Path $Base -ChildPath "missing" }
            "file"     { $File = Join-Path -Path $Base -ChildPath "file.txt"; [System.IO.File]::WriteAllText($File, "x"); $File }
            "registry" { "HKCU:\Software" }
            "empty"    { "" }
        }
        # Run from an empty folder, so a report written to the current location would be seen
        Push-Location -LiteralPath $Base
        Try {
            $Run = Invoke-OZOScript -Arguments @{ OutDir = $Target }
        } Finally {
            Pop-Location
        }
        $Run.Crash | Should -BeNullOrEmpty
        Get-LogText $Run "Error" | Should -Match ("(?m)^" + [Regex]::Escape($Target + " does not exist or is not writable.") + "$")
        @($Run.Calls | Where-Object { $_.Command -eq "Export-Excel" }).Count | Should -Be 0
        @(Get-ChildItem -LiteralPath $Base -Filter "*.xlsx").Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
    }
    It "logs that OutDir is not writable, and exits with 1, when the account can't create files there" {
        $Folder = Join-Path -Path (New-OZOTestFolder) -ChildPath "locked"
        $null = New-Item -ItemType Directory -Path $Folder
        $Sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $null = & icacls.exe $Folder /deny ("*" + $Sid + ":(W)")
        $LASTEXITCODE | Should -Be 0
        Try {
            # Prove the lock works before relying on it
            { [System.IO.File]::WriteAllText((Join-Path -Path $Folder -ChildPath "x.txt"), "x") } | Should -Throw
            $Run = Invoke-OZOScript -Arguments @{ OutDir = $Folder }
        } Finally {
            $null = & icacls.exe $Folder /remove:d ("*" + $Sid)
        }
        $Run.Crash | Should -BeNullOrEmpty
        Get-LogText $Run "Error" | Should -Match ([Regex]::Escape($Folder + " does not exist or is not writable."))
        $Run.ExitCode | Should -Be 1
    }
    It "logs an error, writes no workbook and exits with 1 when the users can't be read" {
        $global:OZOTestState.Failures["Get-OZOADUsers"] = "The server has rejected the client credentials."
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        Get-LogText $Run "Error" | Should -Match ([Regex]::Escape("Failed to get AD users. Error message is: The server has rejected the client credentials."))
        $Run.Files.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
    }
    It "logs an error instead of success, doesn't crash and exits with 1 when Export-Excel <Label>" -ForEach @(
        @{ Label = "throws"; Key = "Export-Excel" }
        @{ Label = "writes a non-terminating error"; Key = "Export-Excel-NonTerminating" }
    ) {
        $global:OZOTestState.Failures[$Key] = "The process cannot access the file because it is being used by another process."
        $Run = Invoke-OZOScript
        $Run.Crash | Should -BeNullOrEmpty
        Get-LogText $Run "Error" | Should -Match ("Failed to write .+" + [Regex]::Escape($script:ReportName) + "\. Error message is: The process cannot access the file")
        Get-LogText $Run "Information" | Should -Not -Match "Export Complete"
        $Run.ExitCode | Should -Be 1
    }
    It "logs an error, doesn't open it and exits with 1 when a <Label> already exists at the report path" -ForEach @(
        @{ Label = "file"; Kind = "file" }
        @{ Label = "folder"; Kind = "folder" }
        @{ Label = "broken junction"; Kind = "junction" }
    ) {
        $Folder = New-OZOTestFolder
        $Target = Join-Path -Path $Folder -ChildPath $script:ReportName
        Switch ($Kind) {
            "file"     { [System.IO.File]::WriteAllText($Target, "planted") }
            "folder"   { $null = New-Item -ItemType Directory -Path $Target }
            "junction" {
                # A junction needs no Administrator rights; removing its target leaves it broken, so only its own attributes show it
                $Gone = Join-Path -Path $Folder -ChildPath "gone"
                $null = New-Item -ItemType Directory -Path $Gone
                $null = & cmd.exe /d /c mklink /J $Target $Gone
                $LASTEXITCODE | Should -Be 0
                [System.IO.Directory]::Delete($Gone)
            }
        }
        $Run = Invoke-OZOScript -Arguments @{ OutDir = $Folder }
        $Run.Crash | Should -BeNullOrEmpty
        Get-LogText $Run "Error" | Should -Match ([Regex]::Escape("Failed to write " + $Target + ". A file, folder or link already exists at that path"))
        Get-LogText $Run "Information" | Should -Not -Match "Export Complete"
        @($Run.Calls | Where-Object { $_.Command -eq "Export-Excel" }).Count | Should -Be 0
        If ($Kind -eq "file") { [System.IO.File]::ReadAllText($Target) | Should -BeExactly "planted" }
        $Run.ExitCode | Should -Be 1
    }
    It "lets a calling script catch an unexpected exception, with exit code 1" {
        $global:OZOTestState.LoggerBroken = $true
        $Run = Invoke-OZOScript
        $Run.Crash | Should -Not -BeNullOrEmpty
        $Run.Crash.Exception.Message | Should -Match "broken logger|Guid"
        $Run.ExitCode | Should -Be 1
    }
}
