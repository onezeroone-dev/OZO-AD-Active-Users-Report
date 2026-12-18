<#
    .SYNOPSIS
    Runs the OZO-AD-Active-Users-Report unit tests.
    .DESCRIPTION
    Imports Pester 5.5 or later explicitly, because Windows PowerShell 5.1 ships with Pester 3.4, then runs every test in the Tests\Unit folder. The unit tests replace the ActiveDirectory, ImportExcel, OZO, OZOAD, OZOFiles, OZOLogger and OZOStrings modules with fakes, so they need neither those modules nor a domain; they must not be run in an elevated session. The fake OZO and OZOStrings modules hold the functions the script takes from them, copied unchanged from the development copies of those modules, which must be cloned beside this repository or in the folder named by OZO_DEV_MODULE_ROOT. ImportExcel.Tests.ps1 checks the real ImportExcel, and is skipped when it isn't installed. Run the script in both PowerShell 7 and Windows PowerShell 5.1.

    The script exits with 0 only when the whole run passed. Otherwise it exits with the number of failed tests, containers and blocks (at least 1), so a test file that fails to load also fails the run. It writes a warning naming each skipped test, with its reason; skipped tests don't change the exit code. It refuses to run in an elevated session, exiting with 1, so that a fake that fails to load has the least chance of reaching a real domain.
    .PARAMETER Output
    Specifies the Pester output verbosity: None, Normal, Detailed or Diagnostic. The default is Normal.
    .PARAMETER ScriptPath
    Runs only the tests that run the script (Script.Tests.ps1 and ExitCode.Tests.ps1) against another copy of it, for example version 1.0.0, to show which bugs the tests catch. Expect failures.
    .EXAMPLE
    pwsh -NoProfile -File .\Tests\Invoke-UnitTests.ps1
    Runs the unit tests in PowerShell 7.
    .EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tests\Invoke-UnitTests.ps1
    Runs the unit tests in Windows PowerShell 5.1.
#>

# Parameters
[CmdletBinding()]
Param (
    [Parameter(Mandatory = $false)][ValidateSet("None", "Normal", "Detailed", "Diagnostic")][String]$Output = "Normal",
    [Parameter(Mandatory = $false)][String]$ScriptPath = ""
)
# Determine if the session is elevated
If ((New-Object -TypeName Security.Principal.WindowsPrincipal -ArgumentList ([Security.Principal.WindowsIdentity]::GetCurrent())).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) -eq $true) {
    # Session is elevated; refuse to run, because a fake that failed to load could then reach a real domain
    Write-Error -Message "Run the unit tests in a session that isn't elevated. They use fake modules and never need Administrator rights." -ErrorAction Continue
    exit 1
}
# Import Pester 5.5 or later; Windows PowerShell 5.1 ships with Pester 3.4
Import-Module -Name Pester -MinimumVersion 5.5.0 -ErrorAction Stop
# Configure Pester to run the unit tests
$Configuration = New-PesterConfiguration
$Unit = Join-Path -Path $PSScriptRoot -ChildPath "Unit"
# Determine if another copy of the script was named
If ([String]::IsNullOrEmpty($ScriptPath) -eq $false) {
    # Another copy was named; only the tests that run the script can run against it, and the support script reads its path from the environment
    $env:OZO_SCRIPT_UNDER_TEST = (Resolve-Path -LiteralPath $ScriptPath -ErrorAction Stop).ProviderPath
    $Configuration.Run.Path = @((Join-Path -Path $Unit -ChildPath "Script.Tests.ps1"), (Join-Path -Path $Unit -ChildPath "ExitCode.Tests.ps1"))
} Else {
    # No other copy; run every unit test against the repository's script
    $env:OZO_SCRIPT_UNDER_TEST = $null
    $Configuration.Run.Path = $Unit
}
$Configuration.Run.PassThru = $true
$Configuration.Output.Verbosity = $Output
# Run the tests
Try {
    $Result = Invoke-Pester -Configuration $Configuration
} Finally {
    $env:OZO_SCRIPT_UNDER_TEST = $null
}
# Iterate over the skipped tests; warn about each one, so a skip is never silent, without changing the exit code
ForEach ($Test in @($Result.Skipped | Where-Object { $null -ne $_ })) {
    # Get the reason that Set-ItResult -Skipped -Because recorded; a test skipped with -Skip, or without -Because, records none
    $Reason = (@($Test.ErrorRecord | Where-Object { $null -ne $_ } | ForEach-Object { $_.Exception.Message -replace '^is skipped(, because |$)', '' } | Where-Object { [String]::IsNullOrWhiteSpace($_) -eq $false }) -join "; ")
    # Determine if no reason was recorded
    If ([String]::IsNullOrEmpty($Reason) -eq $true) {
        # No reason; say so
        $Reason = "no reason given"
    }
    # Warn, naming the test and the reason
    Write-Warning -Message ("Skipped: " + $Test.ExpandedPath + " (" + $Reason + ")")
}
# Report the PowerShell and Pester versions in the verbose stream
Write-Verbose -Message ("PowerShell " + $PSVersionTable.PSVersion + ", Pester " + (Get-Module -Name Pester).Version)
# Determine if the run did not pass; a container that fails to load or a failed BeforeAll leaves its tests uncounted, so FailedCount alone can be 0
If ($Result.Result -ne "Passed") {
    # Run did not pass; exit with the number of failed tests, containers and blocks, and at least 1
    exit ([Math]::Max(1, ($Result.FailedCount + $Result.FailedContainersCount + $Result.FailedBlocksCount)))
}
# Run passed; exit with 0, so the caller sees success
exit 0
