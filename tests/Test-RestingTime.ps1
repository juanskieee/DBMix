$ErrorActionPreference = 'Stop'

# Compile only the pure validation helper; no application, database or real QR records.
Add-Type -Path (Join-Path $PSScriptRoot '..\RestingTimeValidation.cs')

$now = [DateTime]::new(2026, 1, 1, 12, 0, 0)
$cases = @(
    @{ Name = 'Within resting window'; Hours = 4; Review = $false }
    @{ Name = 'Beyond resting window'; Hours = 6; Review = $true }
    @{ Name = 'Clearly overdue'; Hours = 150; Review = $true }
)

foreach ($machine in 1, 2) {
    foreach ($case in $cases) {
        # Use synthetic timestamps only, never modify stored transaction dates.
        $removed = $now.AddHours(-$case.Hours)
        $actual = [DB_MixPage.RestingTimeValidation]::RequiresQcReview(
            ($now - $removed), ($machine -eq 2))
        if ($actual -ne $case.Review) {
            throw "Machine $machine - $($case.Name): expected $($case.Review), got $actual"
        }
        Write-Host "PASS: Machine $machine - $($case.Name)"
    }
}
Write-Host 'All six synthetic QC checks passed. No production records accessed.'
