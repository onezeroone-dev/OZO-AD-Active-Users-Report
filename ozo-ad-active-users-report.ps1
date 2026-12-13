#Requires -Version 5.1
#Requires -Modules ActiveDirectory,ImportExcel,@{ModuleName="OZO";ModuleVersion="1.6.0"},OZOAD,OZOLogger

<#PSScriptInfo
    .VERSION 1.1.0
    .GUID 212d85f0-e58c-4578-8fce-5cd4c33f1c75
    .AUTHOR Andy Lievertz <alievertz@onezeroone.dev>
    .COMPANYNAME One Zero One
    .COPYRIGHT Copyright (C) 2025-2026 Andy Lievertz. Released under the GNU General Public License, version 2 only (GPL-2.0-only).
    .TAGS
    .LICENSEURI https://github.com/onezeroone-dev/OZO-AD-Active-Users-Report/blob/main/LICENSE
    .PROJECTURI https://github.com/onezeroone-dev/OZO-AD-Active-Users-Report
    .ICONURI
    .EXTERNALMODULEDEPENDENCIES ActiveDirectory
    .REQUIREDSCRIPTS
    .EXTERNALSCRIPTDEPENDENCIES
    .RELEASENOTES https://github.com/onezeroone-dev/OZO-AD-Active-Users-Report/blob/main/CHANGELOG.md
    .PRIVATEDATA
#>

<#
    .SYNOPSIS
    Creates an Excel report of the enabled users in the current Active Directory domain.
    .DESCRIPTION
    The ozo-ad-active-users-report script gets every enabled user in the current domain and writes one row for each to a new Excel (.xlsx) workbook in the OutDir folder. The columns are Surname, GivenName, SamAccountName, PasswordLastSet, Days Since Password Last Set, Password Expiration Date, Title, Office and Department. The file name is the current local date and time (yyyyMMddHHmmss), a hyphen, the domain name and -OZO-AD-Active-Users-Report.xlsx.

    Before it writes anything, the script checks that it can read the domain and that OutDir is an existing file system folder that it can create files in. If a check fails, the users can't be read, a file, folder or link already exists at the report path, or the workbook can't be written, the script logs an error and exits with code 1. When the domain has no enabled users, it logs a warning, writes no workbook and exits with code 0.
    .PARAMETER OutDir
    Specifies the folder to write the Excel report to. Defaults to the current location.
    .PARAMETER WhatIf
    Shows what would happen if the script runs. The checks still run, the users are still read and messages are still logged; no report is written.
    .PARAMETER Confirm
    Prompts you for confirmation before writing the Excel report.
    .EXAMPLE
    ozo-ad-active-users-report
    Writes the report to the current location.
    .EXAMPLE
    ozo-ad-active-users-report -OutDir "C:\Reports"
    Writes the report to C:\Reports.
    .EXAMPLE
    ozo-ad-active-users-report -OutDir "C:\Reports" -WhatIf
    Runs the checks, reads the users and shows the path of the report that would be written, without writing it.
    .INPUTS
    None. You can't pipe objects to this script.
    .OUTPUTS
    None. The script doesn't write objects to the pipeline. It writes one Excel (.xlsx) file to the OutDir folder, and exits with code 1 when the process fails.
    .LINK
    https://github.com/onezeroone-dev/OZO-AD-Active-Users-Report/blob/main/README.md
    .NOTES
    An empty Days Since Password Last Set cell means the password has never been set or must be changed at next logon. An empty Password Expiration Date cell means the password never expires or must be changed at next logon.

    Requires Windows PowerShell 5.1 or PowerShell 7, and the ActiveDirectory, ImportExcel, OZO (1.6.0 or later), OZOAD and OZOLogger modules. Messages are written through OZOLogger to the Windows Event Log, and in an interactive session also to the console. Writing to the event log doesn't support -WhatIf, so messages are logged even with -WhatIf.

    The workbook holds personal data about every enabled user: names, account names, job titles, offices, departments and password dates. Write it to a folder that only the people who need it can read.

    Copyright (C) 2025-2026 Andy Lievertz. SPDX-License-Identifier: GPL-2.0-only. This program is free software; you can redistribute it and/or modify it under the terms of the GNU General Public License version 2 as published by the Free Software Foundation. It is distributed in the hope that it will be useful, but WITHOUT ANY WARRANTY; without even the implied warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See https://www.gnu.org/licenses/old-licenses/gpl-2.0.html for details.
#>

# Parameters
[CmdletBinding(SupportsShouldProcess=$true,ConfirmImpact="Low")]
Param (
    [Parameter(Mandatory=$false,HelpMessage="Specifies the folder to write the Excel report to. Defaults to the current location.")][String]$OutDir = (Get-Location)
)

# Use strict mode to catch uninitialized variables and missing properties
Set-StrictMode -Version Latest

# CLASSES
# OZOADActiveUsers class
Class OZOADActiveUsers {
    # PROPERTIES: Booleans, DateTimes, Strings
    [Boolean]  $Validates    = $true
    [DateTime] $todayDate    = (Get-Date)
    [String]   $excelPath    = $null
    [String]   $outDir       = $null
    # PROPERTIES: PSCustomObjects
    [PSCustomObject] $adDomain  = $null
    [PSCustomObject] $ozoLogger = $null
    # PROPERTIES: PSCmdlets
    [System.Management.Automation.PSCmdlet] $scriptCmdlet = $null
    # PROPERTIES: PSCustomObject Lists
    [System.Collections.Generic.List[PSCustomObject]] $activeADUsers = @()
    # METHODS: Constructor method
    OZOADActiveUsers([String]$OutDir,[System.Management.Automation.PSCmdlet]$ScriptCmdlet) {
        # Set properties; ScriptCmdlet resolves OutDir against the PowerShell location and honours -WhatIf and -Confirm
        $this.outDir       = $OutDir
        $this.scriptCmdlet = $ScriptCmdlet
        # Create a logger
        $this.ozoLogger = (New-OZOLogger)
        # Log a process start message
        $this.ozoLogger.Write("Process starting.","Information")
        # Determine if the environment validates
        If ($this.ValidateEnvironment() -eq $true) {
            # Environment validates; determine if getting the active users fails
            If ($this.GetActiveUsers() -eq $false) {
                # Getting the users failed; the method logged the error
                $this.Validates = $false
            # ElseIf determine if the report fails
            } ElseIf ($this.Report() -eq $false) {
                # Report failed; the method logged the error
                $this.Validates = $false
            }
        } Else {
            # Environment does not validate; log error
            $this.ozoLogger.Write("Environment does not validate.","Error")
            $this.Validates = $false
        }
        # Log a process end message
        $this.ozoLogger.Write("Process complete.","Information")
    }
    # METHODS: Validate environment method
    Hidden [Boolean] ValidateEnvironment() {
        # Control variable
        [Boolean] $Return = $true
        # Try to get domain information
        Try {
            $this.adDomain = (Get-ADDomain -ErrorAction Stop)
            # Success
        } Catch {
            # Failure; create a dummy object to support the OutDir test
            $this.adDomain = [PSCustomObject]@{Name = "NULL"}
            # Log the error and set return
            $this.ozoLogger.Write(("Unable to obtain AD domain information. Error message is: " + $_),"Error")
            $Return = $false
        }
        # Get the full path of OutDir if it is a writable file system folder
        [String] $outFolder = $this.GetWritableFolder()
        # Determine if OutDir is writable
        If ([String]::IsNullOrEmpty($outFolder) -eq $false) {
            # OutDir is writable; use the domain name found above, without asking the domain again
            $this.excelPath = (Join-Path -Path $outFolder -ChildPath ((Get-OZO8601Date -Time) + "-" + $this.adDomain.Name + "-OZO-AD-Active-Users-Report.xlsx"))
        } Else {
            # OutDir is not writable; log error
            $this.ozoLogger.Write(($this.outDir + " does not exist or is not writable."),"Error")
            $Return = $false
        }
        # Return
        return $Return
    }
    # METHODS: Get writable folder method
    Hidden [String] GetWritableFolder() {
        # Determine if OutDir is empty; an empty path would otherwise resolve to the current location
        If ([String]::IsNullOrWhiteSpace($this.outDir) -eq $true) {
            # OutDir is empty; return nothing
            return $null
        }
        # Try to resolve OutDir against the PowerShell location, with brackets taken literally, and create a probe file that the system deletes when it is closed
        Try {
            [System.Management.Automation.ProviderInfo] $Provider = $null
            [System.Management.Automation.PSDriveInfo]  $Drive    = $null
            [String] $Folder = $this.scriptCmdlet.SessionState.Path.GetUnresolvedProviderPathFromPSPath($this.outDir,[ref]$Provider,[ref]$Drive)
            # Determine if the path is not an existing file system folder
            If ($Provider.Name -ne "FileSystem" -or [System.IO.Directory]::Exists($Folder) -eq $false) {
                # Path is not an existing file system folder; return nothing
                return $null
            }
            # Create and close the probe file; CreateNew never opens an existing file, and the probe ignores -WhatIf so that -WhatIf runs the same checks
            [System.IO.FileStream]::new([System.IO.Path]::Combine($Folder,("ozo-ad-active-users-report-" + [Guid]::NewGuid().ToString("N") + ".tmp")),[System.IO.FileMode]::CreateNew,[System.IO.FileAccess]::Write,[System.IO.FileShare]::None,1,[System.IO.FileOptions]::DeleteOnClose).Dispose()
            # Success; return the full path
            return $Folder
        } Catch {
            # Failure; report the reason in the verbose stream and return nothing
            Write-Verbose -Message ("Unable to write to " + $this.outDir + ": " + $_.Exception.Message)
            return $null
        }
    }
    # METHODS: Get active users method
    Hidden [Boolean] GetActiveUsers() {
        # Try to get the enabled users
        Try {
            # Iterate over the returned entries; ForEach-Object unrolls the single array that OZOAD 1.0.0 returns
            ForEach ($adUser in @(Get-OZOADUsers -Enabled -UserProperties Department,GivenName,"msDS-UserPasswordExpiryTimeComputed",Office,PasswordLastSet,SAMAccountName,Surname,Title -ErrorAction Stop | ForEach-Object -Process { $_ })) {
                # Determine if the entry is a user and not an empty result
                If ($null -ne $adUser) {
                    # Entry is a user; add it to the list
                    $this.activeADUsers.Add($adUser)
                }
            }
            # Success; return true
            return $true
        } Catch {
            # Failure; log the error and return false
            $this.ozoLogger.Write(("Failed to get AD users. Error message is: " + $_),"Error")
            return $false
        }
    }
    # METHODS: Get property value method; returns the value of a property, or null when the object doesn't have it
    Hidden static [Object] GetPropertyValue([PSObject]$InputObject,[String]$Name) {
        # Get the property
        $Property = $InputObject.PSObject.Properties[$Name]
        # Determine if the property is missing
        If ($null -eq $Property) {
            # Property is missing; return null
            return $null
        }
        # Return the value
        return $Property.Value
    }
    # METHODS: Get days since method; returns the whole days from LastSet (PasswordLastSet) to Today, or null when the password has never been set
    Hidden static [Object] GetDaysSince([Object]$LastSet,[DateTime]$Today) {
        # Determine if LastSet is not a date
        If ($LastSet -isnot [DateTime]) {
            # LastSet is not a date; return null for an empty cell
            return $null
        }
        # Return the days
        return (New-TimeSpan -Start $LastSet -End $Today).Days
    }
    # METHODS: Get expiration date method; returns the local date and time from msDS-UserPasswordExpiryTimeComputed, or null
    Hidden static [Object] GetExpirationDate([Object]$FileTime) {
        # Control variable
        [Int64] $Value = 0
        # Determine if the value is missing, not a number, or 0 (the password must be changed at next logon)
        If ($null -eq $FileTime -or [Int64]::TryParse([String]$FileTime,[ref]$Value) -eq $false -or $Value -le 0) {
            # No expiry date; return null for an empty cell
            return $null
        }
        # Determine if the value is within two days of the last date .NET can hold; 0x7FFFFFFFFFFFFFFF (the password never expires) is beyond it
        If ($Value -ge ([DateTime]::MaxValue.Ticks - [DateTime]::new(1601,1,1).Ticks - [TimeSpan]::FromDays(2).Ticks)) {
            # Beyond the last valid date; return null for an empty cell, without raising an exception that would land in $Error
            return $null
        }
        # Try to convert the value
        Try {
            # Success; return the local date and time
            return [DateTime]::FromFileTime($Value)
        } Catch {
            # Not a valid date; return null for an empty cell
            return $null
        }
    }
    # METHODS: Get literal text method; returns text that starts with = + - or @ wrapped in a StringBuilder, so that Export-Excel writes it as a plain text cell instead of a formula (CWE-1236), and returns any other value unchanged; Export-Excel turns a string starting with = into a formula and number-like strings into numbers, but writes any other object as the text of its ToString(), so the visible text stays the same (an apostrophe in front would show in an .xlsx cell)
    Hidden static [Object] GetLiteralText([Object]$Value) {
        # Determine if the value is text that starts with a character that a spreadsheet reads as the start of a formula
        If ($Value -is [String] -and $Value -match '^[=+\-@]') {
            # Value starts a formula; return it wrapped, keeping the original text visible
            return [System.Text.StringBuilder]::new($Value)
        }
        # Return the value unchanged
        return $Value
    }
    # METHODS: Test path in use method; returns true when a file, folder or link (even a broken one) already exists at Path, or when that can't be checked
    Hidden static [Boolean] TestPathInUse([String]$Path) {
        # Try to get the attributes; FileInfo returns -1 when nothing exists at the path, and reports a link itself rather than its target
        Try {
            # Success; return whether anything exists at the path
            return ([Int]([System.IO.FileInfo]::new($Path).Attributes) -ne -1)
        } Catch {
            # The path can't be checked; report it as in use, so the report isn't written over something unknown
            return $true
        }
    }
    # METHODS: Report method
    Hidden [Boolean] Report() {
        # Control variable
        [Boolean] $Return = $true
        # Determine if no users were found
        If ($this.activeADUsers.Count -eq 0) {
            # No users were found; warn that no report was written, which is not a failure
            $this.ozoLogger.Write("No enabled users were found, so no report was written.","Warning")
        # ElseIf determine if ShouldProcess allows the report; ShouldProcess honours -WhatIf and -Confirm
        } ElseIf ($this.scriptCmdlet.ShouldProcess($this.excelPath,"Export Excel report")) {
            # Report is allowed; determine if something already exists at the report path, which Export-Excel would open and keep instead of replacing
            If ([OZOADActiveUsers]::TestPathInUse($this.excelPath) -eq $true) {
                # Path is in use; log the error and write nothing
                $this.ozoLogger.Write(("Failed to write " + $this.excelPath + ". A file, folder or link already exists at that path, or the path can't be checked; the report was not written."),"Error")
                $Return = $false
            } Else {
                # Path is free; try to export the desired properties to Excel
                Try {
                    # Select the report columns, in order
                    [PSCustomObject[]] $Rows = @($this.activeADUsers | Select-Object -Property Surname,
                    GivenName,
                    SamAccountName,
                    PasswordLastSet,
                    @{Name = "Days Since Password Last Set"; Expression = {[OZOADActiveUsers]::GetDaysSince([OZOADActiveUsers]::GetPropertyValue($_,"PasswordLastSet"),$this.todayDate)}},
                    @{Name = "Password Expiration Date"; Expression = {[OZOADActiveUsers]::GetExpirationDate([OZOADActiveUsers]::GetPropertyValue($_,"msDS-UserPasswordExpiryTimeComputed"))}},
                    Title,
                    Office,
                    Department)
                    # Iterate over the rows; keep text that a user can set, such as Office, from becoming a formula
                    ForEach ($Row in $Rows) {
                        # Iterate over the cells in the row; wrap text that would start a formula
                        ForEach ($Property in $Row.PSObject.Properties) {
                            $Property.Value = [OZOADActiveUsers]::GetLiteralText($Property.Value)
                        }
                    }
                    # Set the Export-Excel parameters; determine if this version of ImportExcel can be told not to turn text that looks like a web address into a link (ImportExcel 7.8.5 and later)
                    [Hashtable] $exportParameters = @{Path = $this.excelPath}
                    If ((Get-Command -Name "Export-Excel").Parameters.ContainsKey("NoHyperLinkConversion") -eq $true) {
                        # Supported; write such text as plain text in every column
                        $exportParameters["NoHyperLinkConversion"] = "*"
                    }
                    # Export the rows
                    $Rows | Export-Excel @exportParameters -ErrorAction Stop
                    # Success; log a help message
                    $this.ozoLogger.Write(("Export Complete. Please see " + $this.excelPath + "."),"Information")
                } Catch {
                    # Failure; log the error
                    $this.ozoLogger.Write(("Failed to write " + $this.excelPath + ". Error message is: " + $_),"Error")
                    $Return = $false
                }
            }
        }
        # Return
        return $Return
    }
}

# MAIN
# Variables; Problem is an unexpected error, if any
[OZOADActiveUsers] $ozoADActiveUsers = $null
$Problem = $null
# Try to create an instance of the OZOADActiveUsers object; the constructor runs the whole process
Try {
    $ozoADActiveUsers = [OZOADActiveUsers]::new($OutDir,$PSCmdlet)
    # Success
} Catch {
    # Failure; keep the error, because an exception that escapes the constructor would otherwise let the script carry on and exit with 0
    $Problem = $_
}
# Determine if the process failed
If ($null -eq $ozoADActiveUsers -Or $ozoADActiveUsers.Validates -eq $false) {
    # Process failed; get the first script named on the command line, which is the script that this PowerShell process was started to run, if any
    [String] $startedScript = ([Environment]::GetCommandLineArgs() | Where-Object { $_ -Like "*.ps1" } | Select-Object -First 1)
    # Determine if it is this script and the process was not started with -NoExit
    If ($startedScript -Match ('(^|[\\/])' + [Regex]::Escape((Split-Path -Path $PSCommandPath -Leaf)) + '$') -And @([Environment]::GetCommandLineArgs() | Where-Object { $_ -Match '^[-/]+noe' }).Count -eq 0) {
        # Process was started to run this script; set its exit code, because loading ImportExcel through #Requires makes PowerShell ignore the code given to exit
        $Host.SetShouldExit(1)
    }
    # Determine if an unexpected error stopped the process
    If ($null -ne $Problem) {
        # Unexpected error stopped the process; report it as this script's own error, which a calling script can catch, after setting the exit code for one that doesn't
        $global:LASTEXITCODE = 1
        $PSCmdlet.ThrowTerminatingError($Problem)
    }
    # Exit with a non-zero code so callers such as scheduled tasks can detect the failure
    exit 1
}
