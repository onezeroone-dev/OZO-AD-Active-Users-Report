# Runs a copy of the script with -File in a child process, as a scheduled task does, and checks its exit code.
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification = 'The fake modules and the tests share one fake domain; it is removed in AfterAll.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseDeclaredVarsMoreThanAssignments', '', Justification = 'Pester shares variables between BeforeAll and It.')]
Param ()

BeforeAll {
    . (Join-Path -Path $PSScriptRoot -ChildPath "..\Support\OZOTestSupport.ps1")
    Initialize-OZOTest
}

AfterAll {
    Remove-OZOTest
}

Describe "Exit codes with -File" {
    BeforeEach {
        Reset-OZOTestState
    }
    It "exits with 0 and writes the workbook when the report succeeds, using only the fakes" {
        $Run = Invoke-OZOChild
        $Run.ExitCode | Should -Be 0
        $Run.Reports.Count | Should -Be 1
        # Canary: each fake recorded its call, so the real command didn't answer
        ForEach ($Command in @("Get-ADDomain", "Get-OZOADUsers", "Export-Excel")) { @($Run.Calls) | Should -Contain ($Command + "|" + $(If ($Command -eq "Export-Excel") { $Run.Reports[0].FullName } Else { "" })) }
    }
    It "writes to the current folder by default" {
        $Run = Invoke-OZOChild -NoOutDir
        $Run.ExitCode | Should -Be 0
        @($Run.Reports | ForEach-Object { $_.DirectoryName }) | Should -Be @($Run.Folder)
        # Canary: the fakes answered, so the real commands didn't
        @($Run.Calls) | Should -Contain "Get-ADDomain|"
        @($Run.Calls) | Should -Contain ("Export-Excel|" + $Run.Reports[0].FullName)
    }
    It "exits with 0 and writes the neutralised text, without NoHyperLinkConversion, when ImportExcel is older than 7.8.5" {
        $User = New-OZOTestUser -SamAccountName "mallory" -GivenName "Mal" -Surname "Lory"
        $User.Office = "=1+1"
        $Run = Invoke-OZOChild -State @{ OldImportExcel = $true; Users = @($User) }
        $Run.ExitCode | Should -Be 0
        $Run.Reports.Count | Should -Be 1
        @($Run.Calls) | Should -Contain ("Export-Excel|" + $Run.Reports[0].FullName)
        $Workbook = [System.IO.File]::ReadAllText($Run.Reports[0].FullName) | ConvertFrom-Json
        $Workbook.NoHyperLinkConversion | Should -BeNullOrEmpty
        $Workbook.Rows[0].Office | Should -BeExactly "=1+1"
    }
    It "exits with 0 and writes no workbook when no user is enabled" {
        $Run = Invoke-OZOChild -State @{ Users = @((New-OZOTestUser -SamAccountName "old" -GivenName "Ex" -Surname "Employee" -Enabled $false)) }
        $Run.ExitCode | Should -Be 0
        $Run.Reports.Count | Should -Be 0
        # Canary: the fakes answered, so the real commands didn't
        @($Run.Calls) | Should -Contain "Get-ADDomain|"
        @($Run.Calls) | Should -Contain "Get-OZOADUsers|"
    }
    It "exits with 0 and writes no workbook with -WhatIf" {
        $Run = Invoke-OZOChild -Arguments @("-WhatIf")
        $Run.ExitCode | Should -Be 0
        $Run.Reports.Count | Should -Be 0
        @($Run.Calls) | Should -Contain "Get-OZOADUsers|"
    }
    It "exits with 1 when <Label>" -ForEach @(
        @{ Label = "the domain can't be reached"; State = @{ Failures = @{ "Get-ADDomain" = "Unable to find a default server with Active Directory Web Services running." } }; OutDir = $null }
        @{ Label = "the users can't be read"; State = @{ Failures = @{ "Get-OZOADUsers" = "The server has rejected the client credentials." } }; OutDir = $null }
        @{ Label = "the workbook can't be written"; State = @{ Failures = @{ "Export-Excel" = "The file is in use." } }; OutDir = $null }
        @{ Label = "the output folder doesn't exist"; State = @{}; OutDir = "C:\ozo-no-such-folder-0b6f\out" }
    ) {
        $Run = Invoke-OZOChild -State $State -OutDir $OutDir
        $Run.ExitCode | Should -Be 1
        $Run.Reports.Count | Should -Be 0
        @($Run.Calls) | Should -Contain "Get-ADDomain|"
    }
    It "exits with 1, leaves the file alone and doesn't call Export-Excel when a file already exists at the report path" {
        $Out = New-OZOTestFolder
        $Planted = Join-Path -Path $Out -ChildPath "20261213120000-CONTOSO-OZO-AD-Active-Users-Report.xlsx"
        [System.IO.File]::WriteAllText($Planted, "planted")
        $Run = Invoke-OZOChild -OutDir $Out
        $Run.ExitCode | Should -Be 1
        [System.IO.File]::ReadAllText($Planted) | Should -BeExactly "planted"
        @($Run.Calls | Where-Object { $_ -like "Export-Excel|*" }).Count | Should -Be 0
        # Canary: the fakes answered, so the real commands didn't
        @($Run.Calls) | Should -Contain "Get-ADDomain|"
        @($Run.Calls) | Should -Contain "Get-OZOADUsers|"
    }
    It "leaves the exit code to a calling script with another name, run with -File, that runs it with the call operator when it fails" {
        # The SetShouldExit guard is only for the process's own -File target; the calling script ends without exit, so its process exits with 0 unless the script under test set the code
        $Run = Invoke-OZOChild -Wrapper -State @{ Failures = @{ "Get-ADDomain" = "Unable to find a default server with Active Directory Web Services running." } }
        $Run.Text | Should -Match "LASTEXITCODE=1\b"
        $Run.ExitCode | Should -Be 0
        $Run.Reports.Count | Should -Be 0
        # Canary: the fakes answered, so the real domain wasn't asked
        @($Run.Calls) | Should -Contain "Get-ADDomain|"
    }
    It "exits with 1, and writes the error, when an unexpected exception stops the script" {
        $Run = Invoke-OZOChild -State @{ LoggerBroken = $true }
        $Run.ExitCode | Should -Be 1
        $Run.Text | Should -Match "broken logger|Guid"
        # Canary: the fake logger answered (the broken logger stops the script before any other command)
        @($Run.Calls) | Should -Contain "New-OZOLogger|"
    }
}

Describe "The module path that the child processes get" {
    It "lists every folder that a child process of this PowerShell searches, so the check for installed modules below sees them all" {
        $Expected = @((Get-OZOTestModulePath -Folder @()) -split ";")
        $OldPath = $env:PSModulePath
        Try {
            $env:PSModulePath = ($Expected -join ";")
            $Child = @(& (Get-Process -Id $PID).Path -NoProfile -NonInteractive -Command '$env:PSModulePath') -join ";"
        } Finally {
            $env:PSModulePath = $OldPath
        }
        @($Child -split ";" | Where-Object { $_ -ne "" }).Count | Should -BeGreaterThan 0
        @($Child -split ";" | Where-Object { $_ -ne "" -and $Expected -notcontains $_.TrimEnd("\") }) | Should -BeNullOrEmpty
    }
}

Describe "Exit codes with -File, for the modules in #Requires" {
    BeforeEach {
        Reset-OZOTestState
    }
    It "exits with 1, without running, when <Label>" -ForEach @(
        @{ Label = "OZO is 1.9.1, older than 1.10.0"; Without = @(); Version = @{ OZO = "1.9.1" }; Name = "OZO" }
        @{ Label = "OZOStrings is 1.4.0, older than 1.5.0"; Without = @(); Version = @{ OZOStrings = "1.4.0" }; Name = "OZOStrings" }
        @{ Label = "OZOStrings isn't installed"; Without = @("OZOStrings"); Version = @{}; Name = "OZOStrings" }
    ) {
        $Root = New-OZOTestModuleRoot -Without $Without -Version $Version
        $ModulePath = Get-OZOTestModulePath -Folder $Root
        # A copy that meets the minimum in any folder the child searches (Windows PowerShell 5.1 adds Program Files) would answer #Requires instead; older copies can't, so they don't stop the test
        $Qualifying = @(Get-OZOQualifyingModule -ModulePath $ModulePath -Except $Root)
        If ($Qualifying.Count -gt 0) { Set-ItResult -Skipped -Because ("a copy that meets the minimum is installed where the child process looks: " + ($Qualifying -join ", ")) }
        $Run = Invoke-OZOChild -ModulePath $ModulePath
        $Run.ExitCode | Should -Be 1
        $Run.Reports.Count | Should -Be 0
        # No fake was called, because PowerShell refused to start the script
        @($Run.Calls) | Should -BeNullOrEmpty
        $Run.Text | Should -Match ("\b" + $Name + "\b")
    }
    It "runs with the real OZO and OZOStrings from their development repositories, and exits with <Code> when <Label>" -ForEach @(
        @{ Label = "the report succeeds"; State = @{}; Code = 0; Reports = 1 }
        @{ Label = "the workbook can't be written"; State = @{ Failures = @{ "Export-Excel" = "The file is in use." } }; Code = 1; Reports = 0 }
        @{ Label = "the domain can't be reached"; State = @{ Failures = @{ "Get-ADDomain" = "Unable to find a default server with Active Directory Web Services running." } }; Code = 1; Reports = 0 }
    ) {
        $Fakes = New-OZOTestModuleRoot -Without "OZO", "OZOStrings"
        $Real = @("OZO", "OZOStrings" | ForEach-Object { Split-Path -Path (Split-Path -Path (Get-OZODevModulePath -Name $_) -Parent) -Parent })
        $ModulePath = Get-OZOTestModulePath -Folder (@($Fakes) + $Real)
        $Qualifying = @(Get-OZOQualifyingModule -ModulePath $ModulePath -Except (@($Fakes) + $Real))
        If ($Qualifying.Count -gt 0) { Set-ItResult -Skipped -Because ("a copy that meets the minimum is installed where the child process looks: " + ($Qualifying -join ", ")) }
        $Run = Invoke-OZOChild -State $State -ModulePath $ModulePath
        $Run.ExitCode | Should -Be $Code
        $Run.Reports.Count | Should -Be $Reports
        # Canary: the fakes of the other modules answered, so the real domain wasn't asked
        @($Run.Calls) | Should -Contain "Get-ADDomain|"
    }
}
