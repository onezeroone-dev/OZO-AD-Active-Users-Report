# Static checks of the script file: syntax, metadata, requirements, parameters, help and the commands it calls.
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseDeclaredVarsMoreThanAssignments', '', Justification = 'Pester shares variables between BeforeAll and It.')]
Param ()

BeforeAll {
    $script:ScriptPath = [System.IO.Path]::GetFullPath((Join-Path -Path $PSScriptRoot -ChildPath "..\..\ozo-ad-active-users-report.ps1"))
    $script:Tokens = $null
    $script:ParseErrors = $null
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:ScriptPath, [ref]$script:Tokens, [ref]$script:ParseErrors)
    $script:Text = [System.IO.File]::ReadAllText($script:ScriptPath)
    $script:Help = $script:Ast.GetHelpContent()
    $script:CommandAsts = @($script:Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.CommandAst] }, $true))
    $script:Parameters = @($script:Ast.ParamBlock.Parameters)
}

Describe "Script file" {
    It "parses without errors" {
        $script:ParseErrors | Should -BeNullOrEmpty
    }
    It "has only printable ASCII characters and CRLF line endings" {
        $script:Text.Length | Should -BeGreaterThan 1000
        $script:Text | Should -Not -Match '[^\x20-\x7E\r\n]'
        $script:Text | Should -Not -Match '(?<!\r)\n|\r(?!\n)'
    }
    It "has valid PowerShell Gallery metadata, keeps its GUID and is version 1.1.1" {
        Import-Module -Name PowerShellGet -ErrorAction Stop
        $Info = Test-ScriptFileInfo -LiteralPath $script:ScriptPath -ErrorAction Stop
        [String]$Info.Version | Should -Be "1.1.1"
        [String]$Info.Guid | Should -Be "212d85f0-e58c-4578-8fce-5cd4c33f1c75"
    }
    It "requires PowerShell 5.1 and the modules it uses, with OZO 1.10.0 and OZOStrings 1.5.0 for the functions it takes from them" {
        $script:Ast.ScriptRequirements.RequiredPSVersion | Should -Be ([Version]"5.1")
        $Modules = @($script:Ast.ScriptRequirements.RequiredModules | ForEach-Object { ($_.Name + " " + $_.Version).Trim() })
        $Modules -join "," | Should -Be "ActiveDirectory,ImportExcel,OZO 1.10.0,OZOAD,OZOLogger,OZOStrings 1.5.0"
    }
    It "names the minimum module versions in its help" {
        $script:Help.Notes | Should -Match "OZO \(1\.10\.0 or later\)"
        $script:Help.Notes | Should -Match "OZOStrings \(1\.5\.0 or later\)"
    }
    It "uses the modules' functions instead of its own copies of them" {
        $Members = @($script:Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.FunctionMemberAst] }, $true) | ForEach-Object { $_.Name })
        $Members | Should -Not -Contain "GetLiteralText"
        $Members | Should -Not -Contain "GetPropertyValue"
        $script:Text | Should -Not -Match "GetCommandLineArgs"
        @($script:CommandAsts | Where-Object { $_.GetCommandName() -eq "Test-OZOProcessScript" } | ForEach-Object { $_.Extent.Text }) | Should -Be @('Test-OZOProcessScript -ScriptPath $PSCommandPath')
        @($script:CommandAsts | Where-Object { $_.GetCommandName() -eq "ConvertTo-OZOExcelLiteral" }).Count | Should -Be 1
        @($script:CommandAsts | Where-Object { $_.GetCommandName() -eq "Get-OZOPropertyValue" }).Count | Should -Be 2
        # The script still sets the exit code itself, which a module function must not do
        $script:Text | Should -Match '\$Host\.SetShouldExit\(1\)'
    }
    It "lists only the modules that aren't on the PowerShell Gallery as external, or Install-Script wouldn't install the others" {
        $script:Text | Should -Match '(?m)^    \.EXTERNALMODULEDEPENDENCIES ActiveDirectory\r?$'
    }
    It "uses strict mode" {
        @($script:Ast.EndBlock.Statements | Where-Object { $_.Extent.Text -eq "Set-StrictMode -Version Latest" }).Count | Should -Be 1
    }
}

Describe "Parameters" {
    It "keeps OutDir as its only parameter: an optional string that defaults to the current location" {
        @($script:Parameters | ForEach-Object { $_.Name.VariablePath.UserPath }) | Should -Be @("OutDir")
        $script:Parameters[0].StaticType | Should -Be ([String])
        $script:Parameters[0].DefaultValue.Extent.Text | Should -Be "(Get-Location)"
        $script:Parameters[0].Attributes.Extent.Text -join " " | Should -Match "Mandatory=\`$false"
    }
    It "supports -WhatIf and -Confirm, and never asks for confirmation by default" {
        $Binding = @($script:Ast.ParamBlock.Attributes | Where-Object { $_.TypeName.Name -eq "CmdletBinding" })[0]
        $Arguments = @{}
        ForEach ($Argument in $Binding.NamedArguments) { $Arguments[$Argument.ArgumentName] = $Argument.Argument.Extent.Text }
        $Arguments["SupportsShouldProcess"] | Should -Be "`$true"
        $Arguments["ConfirmImpact"] | Should -Be '"Low"'
    }
}

Describe "Help" {
    It "has a synopsis, a description and examples" {
        $script:Help.Synopsis.Trim() | Should -Not -Be "See description."
        $script:Help.Synopsis.Trim() | Should -Not -BeNullOrEmpty
        $script:Help.Description.Trim() | Should -Not -BeNullOrEmpty
        $script:Help.Examples.Count | Should -BeGreaterThan 0
    }
    It "describes every parameter, and each HelpMessage matches its .PARAMETER text" {
        ForEach ($Name in @("OutDir", "WhatIf", "Confirm")) { $script:Help.Parameters.Keys | Should -Contain $Name.ToUpper() }
        ForEach ($Parameter in $script:Parameters) {
            $Name = $Parameter.Name.VariablePath.UserPath
            $Message = @($Parameter.Attributes.NamedArguments | Where-Object { $_.ArgumentName -eq "HelpMessage" })[0].Argument.Value
            $Message | Should -Not -BeNullOrEmpty
            $script:Help.Parameters[$Name.ToUpper()].Trim() | Should -Be $Message
        }
    }
}

Describe "Commands" {
    It "calls no command that is neither a fake in the tests nor an allowed built-in" {
        $Fakes = @("Get-ADDomain", "Export-Excel", "Get-OZO8601Date", "Get-OZOADUsers", "New-OZOLogger", "Get-OZOPropertyValue", "Test-OZOProcessScript", "ConvertTo-OZOExcelLiteral")
        $BuiltIns = @("ForEach-Object", "Get-Command", "Get-Date", "Get-Location", "Join-Path", "New-TimeSpan", "Select-Object", "Set-StrictMode", "Write-Verbose")
        $Called = @($script:CommandAsts | ForEach-Object { $_.GetCommandName() } | Sort-Object -Unique)
        $Called.Count | Should -BeGreaterThan 5
        @($Called | Where-Object { $Fakes -notcontains $_ -and $BuiltIns -notcontains $_ }) | Should -BeNullOrEmpty
        # A command called through a variable or an expression has no name, and would escape this check
        @($script:CommandAsts | Where-Object { $null -eq $_.GetCommandName() }).Count | Should -Be 0
    }
    It "passes -ErrorAction Stop to <_>, so Catch also sees its non-terminating errors" -ForEach @("Get-ADDomain", "Get-OZOADUsers", "Export-Excel") {
        $Name = $_
        $Calls = @($script:CommandAsts | Where-Object { $_.GetCommandName() -eq $Name })
        $Calls.Count | Should -BeGreaterThan 0
        ForEach ($Call in $Calls) { $Call.Extent.Text | Should -Match "-ErrorAction Stop" }
    }
}
