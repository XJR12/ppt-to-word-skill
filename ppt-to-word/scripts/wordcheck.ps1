param([Parameter(Mandatory)][string]$Directory,[Parameter(Mandatory)][string]$Output,[string]$Filter='*.docx')
$ErrorActionPreference='Stop'
New-Item -ItemType Directory -Path $Output -Force | Out-Null
Write-Host "Starting Word"
$app=New-Object -ComObject Word.Application
$app.Visible=$false
$app.DisplayAlerts=0
$app.AutomationSecurity=3
try {
    foreach($file in (Get-ChildItem -LiteralPath $Directory -Filter $Filter -File | Where-Object { !$_.Name.StartsWith('~') })){
        $pdf=Join-Path $Output ($file.BaseName+'.pdf')
        if(Test-Path -LiteralPath $pdf){throw "Proof already exists: $pdf"}
        Write-Host "Opening" $file.Name
        $doc=$app.Documents.Open($file.FullName,$false,$true,$false)
        try {
            Write-Host "Paginating"
            $doc.Repaginate()
            Write-Host "Exporting"
            $doc.ExportAsFixedFormat($pdf,17)
            [pscustomobject]@{name=$file.Name;pages=$doc.ComputeStatistics(2);images=$doc.InlineShapes.Count;tables=$doc.Tables.Count;chars=$doc.Characters.Count} | ConvertTo-Json -Compress
        } finally {$doc.Close(0)}
    }
} finally {$app.Quit(0);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)}
