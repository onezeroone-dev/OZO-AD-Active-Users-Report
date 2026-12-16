# Fake ActiveDirectory, ImportExcel, OZO, OZOAD, OZOFiles, OZOLogger and OZOStrings commands for the unit tests. OZOTestSupport.ps1
# writes one fake module for each, all with a copy of this file as the root module; each exports only its own commands. To the OZO and
# OZOStrings copies it appends the functions that the script takes from those modules, unchanged from their development copies.
# The commands work on $global:OZOTestState, an in-memory domain. In a child process, they load it from the JSON file
# named by the environment variable OZO_TEST_STATE. OZOFiles is faked only so that version 1.0.0 of the script, which
# calls Test-OZOPath, can run against the same tests; version 1.1.0 doesn't use it.
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification = 'Seven fake modules share one fake domain with the tests; it is removed in AfterAll.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSShouldProcess', '', Justification = 'The fakes accept -WhatIf and -Confirm as the real commands do, and change nothing real.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification = 'The fakes declare the real parameters so that a misspelt one fails to bind.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Test fakes; they change nothing real.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification = 'Get-OZOADUsers is the name that the script calls, kept by OZOAD as an alias.')]
Param ()

# New-OZOTestState function; private; Users holds one hashtable per user (see New-OZOTestUser in OZOTestSupport.ps1), UsersMode is "Enumerate" (OZOAD 1.1.0 and later) or "SingleArray" (OZOAD 1.0.0, which writes all users as one array), Failures holds an error message for each command that must fail ("Export-Excel-NonTerminating" makes Export-Excel write a non-terminating error), LoggerBroken makes the logger raise a .NET exception, OldImportExcel (read when the module loads) fakes an ImportExcel older than 7.8.5, Rows holds the cells that the fake Export-Excel wrote, InputTypes holds the .NET type name of each value that it received (null for a null value)
Function New-OZOTestState ([String]$SafeRoot = $null) {
    $global:OZOTestState = [PSCustomObject]@{
        Users        = @()
        UsersMode    = "Enumerate"
        Failures     = @{}
        LoggerBroken = $false
        OldImportExcel = $false
        Calls        = [System.Collections.Generic.List[PSCustomObject]]::new()
        Log          = [System.Collections.Generic.List[PSCustomObject]]::new()
        Rows         = @()
        InputTypes   = @()
        SafeRoot     = $SafeRoot
        CallFile     = $null
    }
}

# Determine if this is a child process that has not loaded its state yet; calling a function while the module loads also mimics the real ImportExcel
If ($null -eq (Get-Variable -Name OZOTestState -Scope Global -ErrorAction SilentlyContinue)) {
    New-OZOTestState
    If ([String]::IsNullOrEmpty($env:OZO_TEST_STATE) -eq $false) {
        $Saved = [System.IO.File]::ReadAllText($env:OZO_TEST_STATE) | ConvertFrom-Json
        $global:OZOTestState.SafeRoot     = $Saved.SafeRoot
        $global:OZOTestState.CallFile     = $Saved.CallFile
        $global:OZOTestState.UsersMode    = $Saved.UsersMode
        $global:OZOTestState.LoggerBroken = $Saved.LoggerBroken
        $global:OZOTestState.OldImportExcel = ($Saved.PSObject.Properties.Name -contains "OldImportExcel" -and $Saved.OldImportExcel -eq $true)
        $global:OZOTestState.Users = @(ForEach ($User in @($Saved.Users | Where-Object { $null -ne $_ })) {
            $Copy = @{}
            ForEach ($Property in $User.PSObject.Properties) { $Copy[$Property.Name] = $Property.Value }
            $Copy
        })
        ForEach ($Property in @($Saved.Failures.PSObject.Properties | Where-Object { $null -ne $_ })) { $global:OZOTestState.Failures[$Property.Name] = $Property.Value }
    }
}

# Add-OZOTestCall function; private; records a call, then throws if the test asked for this command to fail
Function Add-OZOTestCall ([String]$Command, [System.Collections.IDictionary]$Bound, [String]$Target) {
    $Copy = @{}
    ForEach ($Key in $Bound.Keys) { $Copy[$Key] = $Bound[$Key] }
    $global:OZOTestState.Calls.Add([PSCustomObject]@{ Command = $Command; Target = $Target; Parameters = $Copy })
    If ([String]::IsNullOrEmpty($global:OZOTestState.CallFile) -eq $false) { [System.IO.File]::AppendAllText($global:OZOTestState.CallFile, ($Command + "|" + $Target + "`r`n")) }
    If ($global:OZOTestState.Failures.ContainsKey($Command)) { throw [System.InvalidOperationException]::new($global:OZOTestState.Failures[$Command]) }
}

# Assert-OZOTestSafePath function; private; throws unless the path is fully qualified and inside the tests' own folder
Function Assert-OZOTestSafePath ([String]$Path) {
    If ([String]::IsNullOrEmpty($Path) -or $Path -notmatch '^[A-Za-z]:\\' -or [String]::IsNullOrEmpty($global:OZOTestState.SafeRoot)) { throw ("Fake refused a path that isn't fully qualified: '" + $Path + "'") }
    If ([System.IO.Path]::GetFullPath($Path).StartsWith($global:OZOTestState.SafeRoot + "\", [StringComparison]::OrdinalIgnoreCase) -eq $false) { throw ("Fake refused a path outside the test folder: " + $Path) }
}

# ActiveDirectory
Function Get-ADDomain {
    [CmdletBinding()] Param ([Parameter(Position = 0)]$Identity, [String]$Server, [PSCredential]$Credential)
    Add-OZOTestCall "Get-ADDomain" $PSBoundParameters ""
    # Name is the short (NetBIOS-style) name in a real domain too
    [PSCustomObject]@{ Name = "CONTOSO"; DNSRoot = "contoso.com"; DistinguishedName = "DC=contoso,DC=com" }
}

# ConvertTo-OZOTestCell function; private; returns a cell value as the real Export-Excel (ImportExcel 7.8.10, Public/Export-Excel.ps1) writes it, in the same order of checks: null and value types (dates, numbers) unchanged, any other object that isn't a string as the text of its ToString(), a string starting with = as an object with Formula, a well-formed absolute URI as an object with Hyperlink (unless NoHyperLinkConversion is *), a number-like string as a number, and any other string unchanged
Function ConvertTo-OZOTestCell ($Value, [String[]]$NoHyperLinkConversion) {
    If ($null -eq $Value -or $Value -is [System.ValueType]) { return $Value }
    If ($Value -isnot [String]) { return $Value.ToString() }
    If ($Value.Length -gt 0 -and $Value[0] -eq '=') { return [PSCustomObject]@{ Formula = ($Value -replace '^=', '') } }
    If ($NoHyperLinkConversion -notcontains '*' -and [System.Uri]::IsWellFormedUriString($Value, [System.UriKind]::Absolute)) { return [PSCustomObject]@{ Hyperlink = $Value } }
    $Number = $null
    If ($Value -match '\d' -and [Double]::TryParse($Value, [System.Globalization.NumberStyles]::Any, [System.Globalization.NumberFormatInfo]::CurrentInfo, [Ref]$Number)) { return $Number }
    return $Value
}

# Invoke-OZOTestExport function; private; records the .NET type of each value received (in OZOTestState.InputTypes), so a test can see what the script wrapped even where the cell rules give the same result, and the rows as cells (in OZOTestState.Rows), and writes a stand-in workbook holding them as JSON, so a test of a child process can read the cells too
Function Invoke-OZOTestExport ([Object[]]$Rows, [String]$Path, [String[]]$NoHyperLinkConversion) {
    $global:OZOTestState.InputTypes = @(ForEach ($Row in $Rows) {
        $Type = [Ordered]@{}
        ForEach ($Property in $Row.PSObject.Properties) { $Type[$Property.Name] = $(If ($null -eq $Property.Value) { $null } Else { $Property.Value.GetType().FullName }) }
        [PSCustomObject]$Type
    })
    $Cells = @(ForEach ($Row in $Rows) {
        $Cell = [Ordered]@{}
        ForEach ($Property in $Row.PSObject.Properties) { $Cell[$Property.Name] = ConvertTo-OZOTestCell -Value $Property.Value -NoHyperLinkConversion $NoHyperLinkConversion }
        [PSCustomObject]$Cell
    })
    $global:OZOTestState.Rows = $Cells
    # Determine if the test asked for a non-terminating error, as a cmdlet inside Export-Excel might write
    If ($global:OZOTestState.Failures.ContainsKey("Export-Excel-NonTerminating")) {
        Write-Error -Message $global:OZOTestState.Failures["Export-Excel-NonTerminating"]
        return
    }
    # Write a stand-in file with .NET, which ignores -WhatIf, so a write that the script fails to guard is seen
    [System.IO.File]::WriteAllText($Path, (ConvertTo-Json -InputObject ([PSCustomObject]@{ NoHyperLinkConversion = (@($NoHyperLinkConversion) -join ","); Rows = $Cells }) -Depth 4 -Compress))
}

# ImportExcel; the real Export-Excel has many more parameters, and the script uses only Path and NoHyperLinkConversion (String[], added in ImportExcel 7.8.5); OldImportExcel fakes an older version without NoHyperLinkConversion
If ($global:OZOTestState.OldImportExcel -eq $true) {
    Function Export-Excel {
        [CmdletBinding()] Param ([Parameter(ValueFromPipeline = $true)]$InputObject, [String]$Path, [String]$WorksheetName)
        Begin {
            # Refuse a path outside the tests' own folder, so no test can write a report anywhere else
            Assert-OZOTestSafePath $Path
            Add-OZOTestCall "Export-Excel" $PSBoundParameters $Path
            $Rows = [System.Collections.Generic.List[Object]]::new()
        }
        Process { If ($null -ne $InputObject) { $Rows.Add($InputObject) } }
        End { Invoke-OZOTestExport -Rows $Rows.ToArray() -Path $Path -NoHyperLinkConversion @() }
    }
} Else {
    Function Export-Excel {
        [CmdletBinding()] Param ([Parameter(ValueFromPipeline = $true)]$InputObject, [String]$Path, [String]$WorksheetName, [String[]]$NoHyperLinkConversion)
        Begin {
            # Refuse a path outside the tests' own folder, so no test can write a report anywhere else
            Assert-OZOTestSafePath $Path
            Add-OZOTestCall "Export-Excel" $PSBoundParameters $Path
            $Rows = [System.Collections.Generic.List[Object]]::new()
        }
        Process { If ($null -ne $InputObject) { $Rows.Add($InputObject) } }
        End { Invoke-OZOTestExport -Rows $Rows.ToArray() -Path $Path -NoHyperLinkConversion $NoHyperLinkConversion }
    }
}

# OZO
Function Get-OZO8601Date {
    [CmdletBinding()] Param ([Switch]$Pretty, [Switch]$Time)
    If ($Time) { "20261213120000" } Else { "20261213" }
}

# OZOAD; the script never pipes to it, so the fake takes no pipeline input; returns what Get-OZOADUser -Enabled -UserProperties returns: Select-Object copies of the user objects, which keep the objects' own property names
Function Get-OZOADUsers {
    [CmdletBinding()] Param ([String[]]$UserList = @(), [String]$UserFile, [String[]]$UserProperties = "*", [Switch]$Enabled, [String]$SearchBase, [Switch]$ContinueOnError, [String]$Server, [PSCredential]$Credential)
    Add-OZOTestCall "Get-OZOADUsers" $PSBoundParameters ""
    $Now = Get-Date
    $Users = @(ForEach ($Spec in @($global:OZOTestState.Users)) {
        If ($Enabled -and $Spec.Enabled -ne $true) { Continue }
        # The extra hour keeps the whole days stable, because the script reads the clock before the users
        $LastSet = If ($null -eq $Spec.PwdDaysAgo) { $null } Else { $Now.AddDays(-1 * $Spec.PwdDaysAgo).AddHours(-1) }
        $Expiry = If ($null -eq $Spec.ExpiryFileTime) { $null } Else { [Int64]$Spec.ExpiryFileTime }
        [PSCustomObject]@{
            DistinguishedName                     = ("CN=" + $Spec.SamAccountName + ",OU=People,DC=contoso,DC=com")
            Enabled                               = $Spec.Enabled
            SamAccountName                        = $Spec.SamAccountName
            GivenName                             = $Spec.GivenName
            Surname                               = $Spec.Surname
            Title                                 = $Spec.Title
            Office                                = $Spec.Office
            Department                            = $Spec.Department
            PasswordLastSet                       = $LastSet
            "msDS-UserPasswordExpiryTimeComputed" = $Expiry
        } | Select-Object -Property $UserProperties
    })
    # Determine how the OZOAD version under test writes its results
    If ($global:OZOTestState.UsersMode -eq "SingleArray") {
        # OZOAD 1.0.0 wrote every user as one object: an array, a single user, or null when nothing matched
        $Result = If ($Users.Count -eq 0) { $null } ElseIf ($Users.Count -eq 1) { $Users[0] } Else { $Users }
        $PSCmdlet.WriteObject($Result)
    } Else {
        $Users
    }
}

# OZOFiles; only version 1.0.0 of the script calls it. Like the real one, it returns False under -WhatIf, because its probe is skipped
Function Test-OZOPath {
    [CmdletBinding(SupportsShouldProcess = $true)] Param ([Parameter(Mandatory = $true)][String]$Path, [Switch]$Writable)
    Add-OZOTestCall "Test-OZOPath" $PSBoundParameters $Path
    If ($Writable -and $WhatIfPreference) { return $false }
    return [System.IO.Directory]::Exists($Path)
}

# OZOLogger; Write takes exactly two arguments, as the real class's method does, and the class has no Log method
Class OZOTestLogger {
    [Void] Write([String]$Message, [String]$Level) {
        # A .NET exception, unlike one that PowerShell throws, only ends the statement that raised it
        If ($global:OZOTestState.LoggerBroken) { $null = [Guid]::Parse("broken logger") }
        $global:OZOTestState.Log.Add([PSCustomObject]@{ Level = $Level; Message = $Message })
        If ([String]::IsNullOrEmpty($global:OZOTestState.CallFile) -eq $false) { [System.IO.File]::AppendAllText($global:OZOTestState.CallFile, ("Log|" + $Level + "|" + $Message + "`r`n")) }
    }
}
Function New-OZOLogger {
    [CmdletBinding()] Param ()
    Add-OZOTestCall "New-OZOLogger" $PSBoundParameters ""
    [OZOTestLogger]::new()
}
