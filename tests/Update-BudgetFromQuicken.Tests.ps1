$updater = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'Update-BudgetFromQuicken.ps1') -Raw

function Get-UpdaterSection {
    param([string]$Start, [string]$End)
    $startIndex = $updater.IndexOf($Start)
    $endIndex = $updater.IndexOf($End, $startIndex)
    if ($startIndex -lt 0 -or $endIndex -lt 0) { throw "Updater section not found: $Start" }
    [scriptblock]::Create($updater.Substring($startIndex, $endIndex - $startIndex))
}

$maps = Get-UpdaterSection '$categoryMap = @{' '# Spreadsheet account name'
$mapping = Get-UpdaterSection '# Translate Quicken entries' 'if (-not $candidates)'
$matching = Get-UpdaterSection '# Index rows by name.' '    # Locate each account by name'

function Invoke-MatchingScenario {
    param([object[]]$Entries, [string[]]$Names)

    . $maps
    $data = [PSCustomObject]@{ Entries = $Entries }
    . $mapping

    $lastRow = $Names.Count
    $namesArr = New-Object 'object[,]' ($lastRow + 1), 2
    $flagsArr = New-Object 'object[,]' ($lastRow + 1), 2
    $formulaArr = New-Object 'object[,]' ($lastRow + 1), 2
    $valueArr = New-Object 'object[,]' ($lastRow + 1), 2
    for ($i = 1; $i -le $lastRow; $i++) {
        $namesArr[$i, 1] = $Names[$i - 1]
        $valueArr[$i, 1] = 0.0
        if ($i -gt 1) { $flagsArr[$i, 1] = 'X' }
    }
    $formulaArr[1, 1] = '=SUM(C2:C10)'
    $DryRun = $true
    $warnings = [System.Collections.Generic.List[string]]::new()
    function Write-Warning { param($Message) $warnings.Add($Message) }
    function Write-Host { }
    . $matching

    [PSCustomObject]@{
        Candidates = @($candidates)
        Updated = $updated
        Warnings = @($warnings)
        BlankRows = @($medicalBlankRows)
    }
}

function New-Transaction {
    param([string]$Name, [string]$Category = 'Home Medicine', [string]$Section = 'EXPENSES', [double]$Amount = 10)
    [PSCustomObject]@{ Type = 'Transaction'; Description = $Name; Category = $Category; Section = $Section; Amount = $Amount }
}

Describe 'Medical CVS matching' {
    It 'matches either spelling in the report to either spreadsheet spelling' {
        foreach ($reportName in @('CVS', 'CVS Pharmacy')) {
            foreach ($sheetName in @('CVS', 'CVS Pharmacy')) {
                $entries = @(
                    [PSCustomObject]@{ Type = 'Category'; Name = 'Medical'; Amount = 10 }
                    (New-Transaction $reportName)
                )
                $result = Invoke-MatchingScenario $entries @('Medical', $sheetName, '')
                $result.Updated | Should Be 1
                $result.BlankRows.Count | Should Be 1
                $result.Warnings.Count | Should Be 0
            }
        }
    }

    It 'combines both medical spellings before matching' {
        $entries = @(
            [PSCustomObject]@{ Type = 'Category'; Name = 'Medical'; Amount = 30 }
            (New-Transaction 'CVS' -Amount 10)
            (New-Transaction 'CVS Pharmacy' -Amount 20)
        )
        $result = Invoke-MatchingScenario $entries @('Medical', 'CVS Pharmacy')
        $candidate = $result.Candidates | Where-Object { $_.Scope -eq 'Medical' }
        $candidate.Name | Should Be 'CVS'
        $candidate.Amount | Should Be 30
        $candidate.Formula | Should Be '=(10)+(20)'
        $result.Updated | Should Be 1
    }

    It 'recognizes a flattened Medical category' {
        $result = Invoke-MatchingScenario @((New-Transaction 'CVS Pharmacy' 'Medical-Prescriptions')) @('Medical', 'CVS')
        $result.Updated | Should Be 1
    }

    It 'does not apply the alias to income transactions' {
        $result = Invoke-MatchingScenario @((New-Transaction 'CVS Pharmacy' 'Salary' 'INCOME')) @('Medical', 'CVS')
        $result.Updated | Should Be 0
        $result.Warnings.Count | Should Be 1
    }

    It 'does not combine a medical alias with the same payee in another scope' {
        $entries = @(
            (New-Transaction 'CVS' 'Salary' 'INCOME' 5)
            (New-Transaction 'CVS Pharmacy' 'Medical-Prescriptions' 'EXPENSES' 10)
        )
        $result = Invoke-MatchingScenario $entries @('Medical', 'CVS', 'CVS Pharmacy')
        $result.Candidates.Count | Should Be 2
        ($result.Candidates | Where-Object { $_.Scope -eq 'Medical' }).Amount | Should Be 10
        ($result.Candidates | Where-Object { $_.Scope -eq 'Income' }).Amount | Should Be 5
    }

    It 'reports ambiguity instead of choosing between both spreadsheet spellings' {
        $result = Invoke-MatchingScenario @((New-Transaction 'CVS' 'Medical-Prescriptions')) @('Medical', 'CVS', 'CVS Pharmacy')
        $result.Updated | Should Be 0
        $result.Warnings.Count | Should Be 1
        $result.Warnings[0] | Should Match 'Ambiguous match'
    }
}
