param([Parameter(Mandatory)][string]$InputPath)
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
try {
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $source = $word.Documents.Open((Resolve-Path -LiteralPath $InputPath).Path, $false, $true)
    try {
        $source.Content.Text
        foreach ($table in $source.Tables) {
            "Table with $($table.Range.Cells.Count) physical cells"
            foreach ($cell in $table.Range.Cells) {
                $value = $cell.Range.Text.Trim([char[]]@(7, 13, 32))
                if ($value) { "$($cell.RowIndex),$($cell.ColumnIndex) $value" }
            }
        }
    }
    finally { $source.Close($false) }
}
finally { $word.Quit() }
