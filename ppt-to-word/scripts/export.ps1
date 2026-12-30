param([Parameter(Mandatory)][string]$Job)
$ErrorActionPreference='Stop'
$base=(Resolve-Path -LiteralPath $Job).Path
$deck=$null
$app=New-Object -ComObject PowerPoint.Application
$sec=$app.AutomationSecurity
$issues=[Collections.Generic.List[string]]::new()
try {
    $app.AutomationSecurity=3
    $file=Join-Path $base 'source.pptx'
    $deck=$app.Presentations.Open($file,-1,0,0)
    $width=$deck.PageSetup.SlideWidth
    $height=$deck.PageSetup.SlideHeight
    $xml=Get-Content -LiteralPath (Join-Path $base 'objects.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    for ($i=1;$i -le $deck.Slides.Count;$i++){
        $slide=$deck.Slides.Item($i)
        $num=$i.ToString('000')
        $page=Join-Path $base "original\$num.png"
        if(!(Test-Path -LiteralPath $page)){
            $slide.Export($page,'PNG',1800,[int](1800*$height/$width))
        }
        $ids=$xml.$num
        if(!$ids){continue}
        foreach($shape in $slide.Shapes){
            $id=$shape.Id
            if ($id -notin $ids) {continue}
            $path=Join-Path $base "assets\$num-$id.png"
            if (Test-Path -LiteralPath $path) {continue}
            try {
                $scale=[math]::Min(3.6,2350.0/[math]::Max(1,[math]::Max($shape.Width,$shape.Height)))
                $shape.Export($path,2,[int]($width*$scale),[int]($height*$scale),1)
            } catch { $issues.Add("$num-$id $($_.Exception.Message)") }
        }
    }
    $issues | Set-Content -Encoding utf8 -LiteralPath (Join-Path $base 'export-errors.log')
    Write-Output "$base : $($deck.Slides.Count) slides. Shape errors: $($issues.Count)"
} finally {
    if($null -ne $deck){$deck.Close()}
    $app.AutomationSecurity=$sec
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
