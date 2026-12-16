<#
    .SYNOPSIS
    Support functions for the OZO-AD-Active-Users-Report unit tests.
    .DESCRIPTION
    Dot-source this script in a BeforeAll block, then call Initialize-OZOTest there, Reset-OZOTestState in BeforeEach and Remove-OZOTest in AfterAll.

    The tests run the script file itself, #Requires lines included, against fake modules that Initialize-OZOTest writes under the Pester TestDrive. Five safeguards keep a test from reaching a real domain or writing outside the TestDrive: the support script and the runner refuse an elevated session; module autoloading is off while the tests run, so a command with no fake fails instead of loading the real module; Invoke-OZOScript and Invoke-OZOChild refuse to run unless every fake command is the one PowerShell would call; a test checks that the script calls no command that isn't a fake or an allowed built-in; and the fake Export-Excel refuses any path outside the TestDrive.

    Set the variable OZOScriptUnderTest before dot-sourcing to test another copy of the script, such as version 1.0.0.
#>

# Parameters
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification = 'The fake modules and the tests share one fake domain; it is removed in AfterAll.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Test helpers; they change only test state and the TestDrive.')]
Param ()

# Determine if the session is elevated
If ((New-Object -TypeName Security.Principal.WindowsPrincipal -ArgumentList ([Security.Principal.WindowsIdentity]::GetCurrent())).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) -eq $true) {
    # Session is elevated; throw, so no test runs where a fake that failed to load could reach a real domain
    throw "Run the unit tests in a session that isn't elevated. They use fake modules and never need Administrator rights."
}

# List the fake modules and their commands
$script:OZOTestModules = [Ordered]@{
    ActiveDirectory = @("Get-ADDomain")
    ImportExcel     = @("Export-Excel")
    OZO             = @("Get-OZO8601Date", "Get-OZOPropertyValue", "Test-OZOProcessScript")
    OZOAD           = @("Get-OZOADUsers")
    OZOFiles        = @("Test-OZOPath")
    OZOLogger       = @("New-OZOLogger")
    OZOStrings      = @("ConvertTo-OZOExcelLiteral")
}
# List the commands that the fake modules take, unchanged, from the development copies of the real modules, because they only compute and reach no system: module name, then the repository folder and the commands
$script:OZODevCommands = [Ordered]@{
    OZO        = @{ Repository = "OZO-PowerShell-Module"; Commands = @("Get-OZOPropertyValue", "Test-OZOProcessScript") }
    OZOStrings = @{ Repository = "OZOStrings-PowerShell-Module"; Commands = @("ConvertTo-OZOExcelLiteral") }
}
# The script under test: the repository's copy unless the runner named another one
$script:OZORepoScript = [System.IO.Path]::GetFullPath((Join-Path -Path $PSScriptRoot -ChildPath "..\..\ozo-ad-active-users-report.ps1"))
$script:ScriptPath = $script:OZORepoScript
If ([String]::IsNullOrEmpty($env:OZO_SCRIPT_UNDER_TEST) -eq $false) { $script:ScriptPath = [System.IO.Path]::GetFullPath($env:OZO_SCRIPT_UNDER_TEST) }

# Get-OZODevModulePath function; returns the manifest of a module's development copy, from the folder named by the environment variable OZO_DEV_MODULE_ROOT or else from beside this repository (the Orchestrator layout); throws unless it exists and is at least the version that the script's #Requires statement names, so the tests never fall back to a copy installed from the PowerShell Gallery
Function Get-OZODevModulePath ([String]$Name) {
    $Root = $env:OZO_DEV_MODULE_ROOT
    If ([String]::IsNullOrEmpty($Root)) { $Root = [System.IO.Path]::GetFullPath((Join-Path -Path $PSScriptRoot -ChildPath "..\..\..")) }
    $Manifest = Join-Path -Path $Root -ChildPath ($script:OZODevCommands[$Name].Repository + "\" + $Name + "\" + $Name + ".psd1")
    If ((Test-Path -LiteralPath $Manifest -PathType Leaf) -eq $false) { throw ("The development copy of " + $Name + " isn't at " + $Manifest + ". Clone its repository beside this one, on its development branch, or set OZO_DEV_MODULE_ROOT to the folder that holds it.") }
    $Required = @([System.Management.Automation.Language.Parser]::ParseFile($script:OZORepoScript, [ref]$null, [ref]$null).ScriptRequirements.RequiredModules | Where-Object { $_.Name -eq $Name })
    $Version = [Version](Import-PowerShellDataFile -LiteralPath $Manifest).ModuleVersion
    If ($Required.Count -eq 1 -and $null -ne $Required[0].Version -and $Version -lt $Required[0].Version) { throw ("The development copy of " + $Name + " at " + $Manifest + " is version " + $Version + "; the script requires " + $Required[0].Version + ".") }
    return $Manifest
}

# Get-OZODevCommandText function; returns the definitions of a module's commands, as written in its development copy
Function Get-OZODevCommandText ([String]$Name) {
    $Module = [System.IO.Path]::ChangeExtension((Get-OZODevModulePath -Name $Name), ".psm1")
    $Ast = [System.Management.Automation.Language.Parser]::ParseFile($Module, [ref]$null, [ref]$null)
    $Text = ForEach ($Command in $script:OZODevCommands[$Name].Commands) {
        $Found = @($Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq $Command }, $false))
        If ($Found.Count -ne 1) { throw ("The development copy of " + $Name + " defines " + $Command + " " + $Found.Count + " times, not once.") }
        $Found[0].Extent.Text
    }
    return ($Text -join "`r`n`r`n")
}

# Initialize-OZOTest function
Function Initialize-OZOTest {
    $script:Root = (Get-Item -LiteralPath $TestDrive).FullName
    $script:ModuleRoot = Join-Path -Path $script:Root -ChildPath "Modules"
    # Write the fake modules
    ForEach ($Name in $script:OZOTestModules.Keys) {
        $Folder = Join-Path -Path $script:ModuleRoot -ChildPath $Name
        $null = New-Item -ItemType Directory -Path $Folder -Force
        Copy-Item -LiteralPath (Join-Path -Path $PSScriptRoot -ChildPath "OZOTestFakes.psm1") -Destination (Join-Path -Path $Folder -ChildPath ($Name + ".psm1"))
        # Determine if the fake takes commands from the module's development copy; append them
        If ($script:OZODevCommands.Contains($Name)) { [System.IO.File]::AppendAllText((Join-Path -Path $Folder -ChildPath ($Name + ".psm1")), ("`r`n# Taken unchanged from the development copy of " + $Name + "`r`n" + (Get-OZODevCommandText -Name $Name) + "`r`n")) }
        New-ModuleManifest -Path (Join-Path -Path $Folder -ChildPath ($Name + ".psd1")) -RootModule ($Name + ".psm1") -ModuleVersion "99.0.0" -FunctionsToExport $script:OZOTestModules[$Name] -CmdletsToExport @() -AliasesToExport @() -VariablesToExport @() -CompatiblePSEditions Desktop, Core
    }
    # Put the fake modules first, turn autoloading off and load them
    $script:OldModulePath = $env:PSModulePath
    $script:OldAutoLoading = Get-Variable -Name PSModuleAutoLoadingPreference -Scope Global -ValueOnly -ErrorAction SilentlyContinue
    $env:PSModulePath = $script:ModuleRoot + ";" + $env:PSModulePath
    Import-Module -Name Microsoft.PowerShell.Management, Microsoft.PowerShell.Utility, Microsoft.PowerShell.Security
    $global:PSModuleAutoLoadingPreference = "None"
    Reset-OZOTestState
    ForEach ($Name in $script:OZOTestModules.Keys) {
        Import-Module -Name (Join-Path -Path $script:ModuleRoot -ChildPath ($Name + "\" + $Name + ".psd1")) -Global -Force
    }
}

# Remove-OZOTest function
Function Remove-OZOTest {
    Remove-Module -Name @($script:OZOTestModules.Keys) -Force -ErrorAction SilentlyContinue
    $env:PSModulePath = $script:OldModulePath
    # Determine if the preference was set before the tests
    If ($null -eq $script:OldAutoLoading) {
        Remove-Variable -Name PSModuleAutoLoadingPreference -Scope Global -ErrorAction SilentlyContinue
    } Else {
        $global:PSModuleAutoLoadingPreference = $script:OldAutoLoading
    }
    Remove-Variable -Name OZOTestState -Scope Global -ErrorAction SilentlyContinue
}

# Reset-OZOTestState function; see New-OZOTestState in OZOTestFakes.psm1 for the meaning of each property
Function Reset-OZOTestState {
    $global:OZOTestState = [PSCustomObject]@{
        Users        = @((New-OZOTestUser -SamAccountName "mmartinez" -GivenName "Mae" -Surname "Martinez"), (New-OZOTestUser -SamAccountName "jchen" -GivenName "Jo" -Surname "Chen" -PwdDaysAgo 40), (New-OZOTestUser -SamAccountName "old" -GivenName "Ex" -Surname "Employee" -Enabled $false))
        UsersMode    = "Enumerate"
        Failures     = @{}
        LoggerBroken = $false
        OldImportExcel = $false
        Calls        = [System.Collections.Generic.List[PSCustomObject]]::new()
        Log          = [System.Collections.Generic.List[PSCustomObject]]::new()
        Rows         = @()
        InputTypes   = @()
        SafeRoot     = $script:Root
        CallFile     = $null
    }
}

# New-OZOTestUser function; returns a fake user specification. PwdDaysAgo $null means the password was never set; ExpiryFileTime is a string, so that JSON keeps all 64 bits, and $null means the attribute is empty
Function New-OZOTestUser ([String]$SamAccountName, [String]$GivenName, [String]$Surname, [Object]$PwdDaysAgo = 10, [Object]$ExpiryFileTime = "default", [Boolean]$Enabled = $true) {
    If ($ExpiryFileTime -eq "default") { $ExpiryFileTime = [String](Get-Date -Year 2027 -Month 3 -Day 1 -Hour 9 -Minute 0 -Second 0 -Millisecond 0).ToFileTime() }
    @{ SamAccountName = $SamAccountName; GivenName = $GivenName; Surname = $Surname; Title = "Analyst"; Office = "Denver"; Department = "IT"; Enabled = $Enabled; PwdDaysAgo = $PwdDaysAgo; ExpiryFileTime = $ExpiryFileTime }
}

# Assert-OZOTestSafe function; throws if PowerShell would call anything but a fake
Function Assert-OZOTestSafe {
    ForEach ($Name in $script:OZOTestModules.Keys) {
        ForEach ($Command in $script:OZOTestModules[$Name]) {
            $Found = Get-Command -Name $Command -ErrorAction SilentlyContinue
            If ($null -eq $Found -or $null -eq $Found.Module -or $Found.Module.ModuleBase.StartsWith($script:ModuleRoot + "\", [StringComparison]::OrdinalIgnoreCase) -eq $false) {
                throw ("Refusing to run the script: " + $Command + " is not the fake command.")
            }
        }
    }
}

# New-OZOTestFolder function; creates a new folder under the TestDrive and returns it
Function New-OZOTestFolder {
    $Folder = Join-Path -Path $script:Root -ChildPath ("run-" + [Guid]::NewGuid().ToString("N"))
    $null = New-Item -ItemType Directory -Path $Folder
    return $Folder
}

# New-OZOTestModuleRoot function; copies the fake modules to a new folder under the TestDrive, leaving out the modules named in Without and giving each module named in Version (a hashtable of name and version) that version, and returns the folder
Function New-OZOTestModuleRoot ([String[]]$Without = @(), [Hashtable]$Version = @{}) {
    $Root = Join-Path -Path (New-OZOTestFolder) -ChildPath "Modules"
    # Create the folder first, so it exists even when every module is left out
    $null = New-Item -ItemType Directory -Path $Root
    ForEach ($Name in $script:OZOTestModules.Keys) {
        If ($Without -contains $Name) { Continue }
        Copy-Item -LiteralPath (Join-Path -Path $script:ModuleRoot -ChildPath $Name) -Destination (Join-Path -Path $Root -ChildPath $Name) -Recurse -Force
        If ($Version.ContainsKey($Name)) { New-ModuleManifest -Path (Join-Path -Path $Root -ChildPath ($Name + "\" + $Name + ".psd1")) -RootModule ($Name + ".psm1") -ModuleVersion $Version[$Name] -FunctionsToExport $script:OZOTestModules[$Name] -CmdletsToExport @() -AliasesToExport @() -VariablesToExport @() -CompatiblePSEditions Desktop, Core }
    }
    return $Root
}

# Get-OZOTestModulePath function; returns a PSModulePath of the given folders followed only by PowerShell's own module folders, so no module installed elsewhere, such as a released OZO, can answer the script's #Requires statement; PowerShell 7 puts its user and Program Files folders first, and Windows PowerShell 5.1 its Program Files folder, unless they are listed, so they are listed here for the tests that check them for installed modules
Function Get-OZOTestModulePath ([String[]]$Folder) {
    $Path = @($Folder)
    If ($PSVersionTable.PSEdition -eq "Core") {
        $Path += (Join-Path -Path ([Environment]::GetFolderPath("MyDocuments")) -ChildPath "PowerShell\Modules")
        $Path += (Join-Path -Path $env:ProgramFiles -ChildPath "PowerShell\Modules")
    } Else {
        $Path += (Join-Path -Path $env:ProgramFiles -ChildPath "WindowsPowerShell\Modules")
    }
    $Path += (Join-Path -Path $PSHOME -ChildPath "Modules")
    return ($Path -join ";")
}

# Get-OZORequiredVersion function; returns the minimum version of a module that the repository's script names in its #Requires statement, or $null if it names none
Function Get-OZORequiredVersion ([Parameter(Mandatory = $true)][String]$Name) {
    $Required = @([System.Management.Automation.Language.Parser]::ParseFile($script:OZORepoScript, [ref]$null, [ref]$null).ScriptRequirements.RequiredModules | Where-Object { $_.Name -eq $Name })
    If ($Required.Count -eq 1) { return $Required[0].Version }
    return $null
}

# Get-OZOChildModulePath function; returns the folders that a child given this PSModulePath really searches, because Windows PowerShell 5.1 adds its Program Files folder and PowerShell 7 its own folders
Function Get-OZOChildModulePath ([Parameter(Mandatory = $true)][String]$ModulePath) {
    $Old = $env:PSModulePath
    Try {
        $env:PSModulePath = $ModulePath
        $Text = & (Get-Process -Id $PID).Path -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command '$env:PSModulePath'
    } Finally {
        $env:PSModulePath = $Old
    }
    return @(([String]$Text).Trim() -split ";" | Where-Object { [String]::IsNullOrWhiteSpace($_) -eq $false })
}

# Get-OZOQualifyingModule function; returns each copy of OZO or OZOStrings, at least the version that the script requires, in the folders that a child given this PSModulePath searches, leaving out the folders in Except; such a copy would answer #Requires in place of the copies a test chooses
Function Get-OZOQualifyingModule ([Parameter(Mandatory = $true)][String]$ModulePath, [String[]]$Except = @()) {
    ForEach ($Folder in (Get-OZOChildModulePath -ModulePath $ModulePath)) {
        If ($Except -contains $Folder) { Continue }
        ForEach ($Name in @("OZO", "OZOStrings")) {
            $Minimum = Get-OZORequiredVersion -Name $Name
            # Determine if a minimum version was read from #Requires; without one, a version compared with $null is always greater, so every copy would wrongly qualify
            If ($null -eq $Minimum) { throw ("The script's #Requires statement gives no minimum version for " + $Name + ", so the check for qualifying copies can't run.") }
            ForEach ($Manifest in @(Get-ChildItem -LiteralPath (Join-Path -Path $Folder -ChildPath $Name) -Filter ($Name + ".psd1") -Recurse -Depth 1 -ErrorAction SilentlyContinue)) {
                $Version = [Version](Import-PowerShellDataFile -LiteralPath $Manifest.FullName).ModuleVersion
                If ($Version -ge $Minimum) { $Manifest.FullName + " (" + $Version + ")" }
            }
        }
    }
}

# Invoke-OZOScript function; runs the script in this session and returns what happened. With -NoOutDir, the script gets no OutDir and uses the current location
Function Invoke-OZOScript ([Hashtable]$Arguments = @{}, [Switch]$NoOutDir) {
    Assert-OZOTestSafe
    $Folder = New-OZOTestFolder
    $Splat = @{}
    If ($NoOutDir -eq $false) { $Splat["OutDir"] = $Folder }
    ForEach ($Key in $Arguments.Keys) { $Splat[$Key] = $Arguments[$Key] }
    $Output = @()
    $Crash = $null
    $ErrorsBefore = $global:Error.Count
    # A sentinel tells "no exit" (the code is unchanged) from "exit 0"
    $global:LASTEXITCODE = 42
    Try {
        $Output = @(& $script:ScriptPath @Splat)
    } Catch {
        # The script throws only for an unexpected error; most tests check that Crash is empty
        $Crash = $_
    }
    return [PSCustomObject]@{
        ExitCode  = $global:LASTEXITCODE
        Crash     = $Crash
        NewErrors = @($global:Error | Select-Object -First ($global:Error.Count - $ErrorsBefore))
        Output    = $Output
        Folder    = $Folder
        Calls     = $global:OZOTestState.Calls
        Log       = $global:OZOTestState.Log
        Rows      = $global:OZOTestState.Rows
        InputTypes = $global:OZOTestState.InputTypes
        Files     = @(Get-ChildItem -LiteralPath $Folder -Force | Where-Object { $_.PSIsContainer -eq $false })
    }
}

# Invoke-OZOChild function; runs a copy of the script with -File in a new process of the same PowerShell, with the fake modules first on PSModulePath, and returns what happened; with ModulePath, the child gets that PSModulePath instead, for example to load other versions of the modules; with Wrapper, the child runs a calling script with another name, which runs the copy with the call operator, writes LASTEXITCODE=<code> and ends without exit
Function Invoke-OZOChild ([String[]]$Arguments = @(), [Hashtable]$State = @{}, [Switch]$NoOutDir, [String]$OutDir = $null, [String]$ModulePath = $null, [Switch]$Wrapper) {
    Assert-OZOTestSafe
    $Folder = New-OZOTestFolder
    $Copy = Join-Path -Path $Folder -ChildPath "ozo-ad-active-users-report.ps1"
    Copy-Item -LiteralPath $script:ScriptPath -Destination $Copy
    $Saved = @{ Users = @($global:OZOTestState.Users); UsersMode = "Enumerate"; Failures = @{}; LoggerBroken = $false; SafeRoot = $script:Root; CallFile = (Join-Path -Path $Folder -ChildPath "calls.txt") }
    ForEach ($Key in $State.Keys) { $Saved[$Key] = $State[$Key] }
    $StateFile = Join-Path -Path $Folder -ChildPath "state.json"
    [System.IO.File]::WriteAllText($StateFile, (ConvertTo-Json -InputObject $Saved -Depth 5))
    $Out = Join-Path -Path $Folder -ChildPath "out"
    $null = New-Item -ItemType Directory -Path $Out
    If ([String]::IsNullOrEmpty($OutDir) -eq $false) { $Out = $OutDir }
    $ScriptArguments = @()
    If ($NoOutDir -eq $false) { $ScriptArguments += @("-OutDir", $Out) }
    $ScriptArguments += $Arguments
    $Launch = @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", $Copy) + $ScriptArguments
    If ($Wrapper -eq $true) {
        # Write the calling script; parameter names stay bare, because a quoted -OutDir would bind as a value
        $Caller = Join-Path -Path $Folder -ChildPath "ozo-test-caller.ps1"
        $Call = @($ScriptArguments | ForEach-Object { If ($_ -match '^-[A-Za-z]+$') { $_ } Else { "'" + ($_ -replace "'", "''") + "'" } }) -join " "
        [System.IO.File]::WriteAllText($Caller, ("& '" + ($Copy -replace "'", "''") + "' " + $Call + "`r`n" + 'Write-Output ("LASTEXITCODE=" + $LASTEXITCODE)' + "`r`n"))
        $Launch = @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", $Caller)
    }
    $OldState = $env:OZO_TEST_STATE
    $OldPath = $env:PSModulePath
    $env:OZO_TEST_STATE = $StateFile
    If ([String]::IsNullOrEmpty($ModulePath) -eq $false) { $env:PSModulePath = $ModulePath }
    Try {
        $Exe = (Get-Process -Id $PID).Path
        # Run from the folder, so a report written to the current location stays in the TestDrive
        Push-Location -LiteralPath $Folder
        [System.Environment]::CurrentDirectory = $Folder
        $Text = @(& $Exe @Launch 2>&1 | ForEach-Object { [String]$_ }) -join "`n"
        $ExitCode = $LASTEXITCODE
    } Finally {
        Pop-Location
        [System.Environment]::CurrentDirectory = (Get-Location -PSProvider FileSystem).ProviderPath
        $env:OZO_TEST_STATE = $OldState
        $env:PSModulePath = $OldPath
    }
    $Calls = @(If (Test-Path -LiteralPath $Saved.CallFile) { Get-Content -LiteralPath $Saved.CallFile })
    return [PSCustomObject]@{
        ExitCode = $ExitCode
        Text     = $Text
        Calls    = $Calls
        Folder   = $Folder
        Reports  = @(Get-ChildItem -LiteralPath $Folder -Recurse -Filter "*.xlsx")
    }
}
