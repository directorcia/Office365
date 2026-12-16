#requires -Version 7.0
#requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
.SYNOPSIS
    Pester 5 tests for the Secure Score control-state rule in m365-ai-ready-export.ps1.
.DESCRIPTION
    Only the latest controlStateUpdates entry (by updatedDateTime) decides whether a
    control is addressed. Ignored, ThirdParty and Reviewed are addressed; Default is open.
    completed, riskAccepted and alternativeMitigation are legacy addressed aliases.
    Matches Analysis/Secure Score/o365-secure-score-extract.ps1.
.EXAMPLE
    Invoke-Pester -Path ./tests/m365-ai-ready-export.SecureScoreState.Tests.ps1
#>

Describe 'm365-ai-ready-export Secure Score control state' {
    BeforeAll {
        $scriptPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'AI-Ready/m365-ai-ready-export.ps1'
        $tokens = $null
        $parseErrors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$parseErrors)
        if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
        $definitions = $ast.FindAll({
                param($node)
                $node -is [System.Management.Automation.Language.FunctionDefinitionAst]
            }, $false)
        foreach ($definition in $definitions) {
            . ([scriptblock]::Create($definition.Extent.Text))
        }

        function Get-StateUpdateFixture {
            param([string]$State, [object]$UpdatedDateTime)
            if ($PSBoundParameters.ContainsKey('UpdatedDateTime')) {
                return [pscustomobject]@{ state = $State; updatedBy = 'admin@contoso.com'; updatedDateTime = $UpdatedDateTime }
            }
            return [pscustomobject]@{ state = $State }
        }

        function Get-SingleControlAssessment {
            # One scored control with 5 points available, so it is either open or addressed-with-points-remaining.
            param([object]$ControlStateUpdates, [switch]$OmitStateUpdates)
            $controlProfile = [ordered]@{ id = 'CtrlA'; title = 'Control A'; maxScore = 10; rank = 1; controlCategory = 'Identity' }
            if (-not $OmitStateUpdates) { $controlProfile.controlStateUpdates = $ControlStateUpdates }
            $scores = @([pscustomobject]@{ controlName = 'CtrlA'; score = 5 })
            return Get-SecureScoreOpenControlAssessment -ControlProfiles @([pscustomobject]$controlProfile) -ControlScores $scores
        }
    }

    Context 'reverted controls' {
        It 'treats a control set to Ignored and later reverted to Default as open' {
            $result = Get-SingleControlAssessment -ControlStateUpdates @(
                Get-StateUpdateFixture -State 'Ignored' -UpdatedDateTime '2026-10-01T00:00:00Z'
                Get-StateUpdateFixture -State 'Default' -UpdatedDateTime '2026-11-01T00:00:00Z'
            )
            $result.OpenControlCount | Should -Be 1
            $result.AddressedWithPointsRemaining | Should -Be 0
            $result.Open[0].id | Should -Be 'CtrlA'
            $result.Open[0].gapClassification | Should -Be 'open'
            $result.Open[0].addressedState | Should -Be ''
            @($result.TopOpen | Where-Object { $_.id -eq 'CtrlA' }).Count | Should -Be 1
        }

        It 'uses updatedDateTime, not array position, when the history is out of order' {
            $result = Get-SingleControlAssessment -ControlStateUpdates @(
                Get-StateUpdateFixture -State 'Default' -UpdatedDateTime '2026-11-01T00:00:00Z'
                Get-StateUpdateFixture -State 'Ignored' -UpdatedDateTime '2026-10-01T00:00:00Z'
            )
            $result.OpenControlCount | Should -Be 1
            $result.AddressedWithPointsRemaining | Should -Be 0
        }

        It 'compares timestamps across offsets and DateTime values' {
            # 2026-11-01T09:00+11:00 is 2026-10-31T22:00Z, earlier than the Default entry.
            $result = Get-SingleControlAssessment -ControlStateUpdates @(
                Get-StateUpdateFixture -State 'Ignored' -UpdatedDateTime '2026-11-01T09:00:00+11:00'
                Get-StateUpdateFixture -State 'Default' -UpdatedDateTime ([datetime]::new(2026, 10, 31, 23, 0, 0, [System.DateTimeKind]::Utc))
            )
            $result.OpenControlCount | Should -Be 1
        }

        It 'uses the later array entry when updates have no timestamp' {
            $reverted = Get-SingleControlAssessment -ControlStateUpdates @(
                Get-StateUpdateFixture -State 'Ignored'
                Get-StateUpdateFixture -State 'Default'
            )
            $reverted.OpenControlCount | Should -Be 1

            $addressed = Get-SingleControlAssessment -ControlStateUpdates @(
                Get-StateUpdateFixture -State 'Default'
                Get-StateUpdateFixture -State 'Ignored'
            )
            $addressed.OpenControlCount | Should -Be 0
            $addressed.AddressedWithPointsRemaining | Should -Be 1
        }

        It 'skips entries with a blank state when finding the latest state' {
            $result = Get-SingleControlAssessment -ControlStateUpdates @(
                Get-StateUpdateFixture -State 'Default' -UpdatedDateTime '2026-10-01T00:00:00Z'
                Get-StateUpdateFixture -State 'Ignored' -UpdatedDateTime '2026-11-01T00:00:00Z'
                Get-StateUpdateFixture -State '' -UpdatedDateTime '2026-12-01T00:00:00Z'
                $null
            )
            $result.OpenControlCount | Should -Be 0
            $result.Gaps[0].addressedState | Should -Be 'Ignored'
        }
    }

    Context 'addressed states' {
        It 'treats a control moved from Default to <State> as addressed' -TestCases @(
            @{ State = 'Reviewed' }
            @{ State = 'ThirdParty' }
            @{ State = 'Ignored' }
        ) {
            param($State)
            $result = Get-SingleControlAssessment -ControlStateUpdates @(
                Get-StateUpdateFixture -State 'Default' -UpdatedDateTime '2026-10-01T00:00:00Z'
                Get-StateUpdateFixture -State $State -UpdatedDateTime '2026-11-01T00:00:00Z'
            )
            $result.OpenControlCount | Should -Be 0
            $result.AddressedWithPointsRemaining | Should -Be 1
            $result.Gaps[0].gapClassification | Should -Be 'addressed-with-points-remaining'
            $result.Gaps[0].addressedState | Should -Be $State
            $result.TotalPointsAvailable | Should -Be 5
        }

        It 'matches <State> regardless of case, spaces and punctuation' -TestCases @(
            @{ State = 'reviewed' }
            @{ State = 'REVIEWED' }
            @{ State = 'Third Party' }
            @{ State = 'third-party' }
            @{ State = ' thirdparty ' }
            @{ State = 'IGNORED' }
        ) {
            param($State)
            $result = Get-SingleControlAssessment -ControlStateUpdates @(Get-StateUpdateFixture -State $State -UpdatedDateTime '2026-11-01T00:00:00Z')
            $result.OpenControlCount | Should -Be 0
            $result.AddressedWithPointsRemaining | Should -Be 1
            $result.Gaps[0].addressedState | Should -Be $State.Trim()
        }

        It 'treats a control whose only state is Default as open' {
            $result = Get-SingleControlAssessment -ControlStateUpdates @(Get-StateUpdateFixture -State 'Default' -UpdatedDateTime '2026-11-01T00:00:00Z')
            $result.OpenControlCount | Should -Be 1
        }
    }

    Context 'legacy aliases' {
        It 'still treats the legacy alias <State> as addressed' -TestCases @(
            @{ State = 'completed' }
            @{ State = 'riskAccepted' }
            @{ State = 'alternativeMitigation' }
            @{ State = 'Risk Accepted' }
        ) {
            param($State)
            $result = Get-SingleControlAssessment -ControlStateUpdates @(Get-StateUpdateFixture -State $State -UpdatedDateTime '2026-11-01T00:00:00Z')
            $result.OpenControlCount | Should -Be 0
            $result.AddressedWithPointsRemaining | Should -Be 1
            $result.Gaps[0].addressedState | Should -Be $State
        }

        It 'treats a legacy alias reverted to Default as open' {
            $result = Get-SingleControlAssessment -ControlStateUpdates @(
                Get-StateUpdateFixture -State 'riskAccepted' -UpdatedDateTime '2026-10-01T00:00:00Z'
                Get-StateUpdateFixture -State 'Default' -UpdatedDateTime '2026-11-01T00:00:00Z'
            )
            $result.OpenControlCount | Should -Be 1
        }
    }

    Context 'empty or missing controlStateUpdates' {
        It 'treats an empty controlStateUpdates array as open' {
            (Get-SingleControlAssessment -ControlStateUpdates @()).OpenControlCount | Should -Be 1
        }

        It 'treats a null controlStateUpdates value as open' {
            (Get-SingleControlAssessment -ControlStateUpdates $null).OpenControlCount | Should -Be 1
        }

        It 'treats a profile without controlStateUpdates as open' {
            (Get-SingleControlAssessment -OmitStateUpdates).OpenControlCount | Should -Be 1
        }

        It 'treats a string controlStateUpdates value as open' {
            (Get-SingleControlAssessment -ControlStateUpdates 'Ignored').OpenControlCount | Should -Be 1
        }

        It 'treats updates that carry no state as open' {
            $result = Get-SingleControlAssessment -ControlStateUpdates @(
                [pscustomobject]@{ updatedDateTime = '2026-11-01T00:00:00Z' }
                $null
            )
            $result.OpenControlCount | Should -Be 1
        }
    }

    Context 'JSON-shaped Graph data' {
        It 'reads controlStateUpdates from a Graph-like JSON profile' {
            $json = @'
{
  "id": "CtrlA", "title": "Control A", "maxScore": 10, "rank": 1, "controlCategory": "Identity",
  "controlStateUpdates": [
    { "assignedTo": "", "comment": "", "state": "Ignored", "updatedBy": "admin@contoso.com", "updatedDateTime": "2026-09-01T01:02:03.456Z" },
    { "assignedTo": "", "comment": "", "state": "Default", "updatedBy": "admin@contoso.com", "updatedDateTime": "2026-10-01T01:02:03.456Z" },
    { "assignedTo": "", "comment": "", "state": "Reviewed", "updatedBy": "admin@contoso.com", "updatedDateTime": "2026-11-01T01:02:03.456Z" }
  ]
}
'@
            $controlProfile = $json | ConvertFrom-Json
            $scores = @([pscustomobject]@{ controlName = 'CtrlA'; score = 5 })
            $result = Get-SecureScoreOpenControlAssessment -ControlProfiles @($controlProfile) -ControlScores $scores
            $result.OpenControlCount | Should -Be 0
            $result.AddressedWithPointsRemaining | Should -Be 1
            $result.Gaps[0].addressedState | Should -Be 'Reviewed'
        }
    }
}
