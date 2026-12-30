param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Target)
$ErrorActionPreference='Stop'
$app=New-Object -ComObject PowerPoint.Application
$sec=$app.AutomationSecurity
$alerts=$app.DisplayAlerts
function Export-Samples($deck,$suffix){
    $count=$deck.Slides.Count
    foreach($i in (@(1,2,5,[int][math]::Ceiling($count/2),$count) | Sort-Object -Unique)){
        if($i -le $count){
            $deck.Slides.Item($i).Export("$Target.$suffix-$i.png",'PNG',960,[int](960*$deck.PageSetup.SlideHeight/$deck.PageSetup.SlideWidth))
        }
    }
}
try {
    $app.AutomationSecurity=3
    if(Test-Path -LiteralPath $Target){throw "Target exists $Target"}
    $deck=$app.Presentations.Open($Source,-1,0,0)
    try {
        $count=$deck.Slides.Count
        if($deck.HasVBProject){
            if($Source.EndsWith('.pptx',[StringComparison]::OrdinalIgnoreCase)){throw 'Unexpected VBA in PPTX'}
            'VBA disabled and omitted from extraction copy' | Set-Content -LiteralPath "$Target.vba.txt" -Encoding UTF8
            $app.DisplayAlerts=1
        }
        Export-Samples $deck 'before'
        if($Source.EndsWith('.pptx',[StringComparison]::OrdinalIgnoreCase)){Copy-Item -LiteralPath $Source -Destination $Target}
        else{$deck.SaveAs($Target,24)}
    } finally {$deck.Close()}
    $deck=$app.Presentations.Open($Target,-1,0,0)
    try {
        if($deck.HasVBProject){throw 'VBA in destination'}
        if($count -ne $deck.Slides.Count){throw 'Slide count changed'}
        Export-Samples $deck 'after'
        Write-Output $count
    } finally {$deck.Close()}
} finally {
    $app.DisplayAlerts=$alerts
    $app.AutomationSecurity=$sec
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
