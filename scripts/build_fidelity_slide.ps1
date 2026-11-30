#requires -Version 5.1
param(
    [Parameter(Mandatory=$true)][string]$PreparedPath,
    [Parameter(Mandatory=$true)][string]$SessionDir,
    [Parameter(Mandatory=$true)][string]$ReportPath
)
$ErrorActionPreference='Stop'
$utf8=New-Object Text.UTF8Encoding($false)
[Console]::OutputEncoding=$utf8
$prepared=Get-Content -LiteralPath $PreparedPath -Raw -Encoding UTF8 | ConvertFrom-Json
$meta=Get-Content -LiteralPath (Join-Path $SessionDir 'live-session.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$state=Get-Content -LiteralPath (Join-Path $SessionDir 'live-status.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$copy=$null
function Save-Report($value){[IO.File]::WriteAllText($ReportPath,($value | ConvertTo-Json -Depth 12),$utf8)}
function File-Hash([string]$path){
    $stream=[IO.File]::OpenRead($path)
    $sha=[Security.Cryptography.SHA256]::Create()
    try{return ([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-','').ToLowerInvariant()}
    finally{$sha.Dispose();$stream.Dispose()}
}
function Invoke-Native([scriptblock]$action){
    for($attempt=0;$attempt -lt 20;$attempt++){
        try{return (& $action)}catch{
            $code=$_.Exception.HResult
            if($_.Exception.InnerException){$code=$_.Exception.InnerException.HResult}
            if($code -in @(-2147418111,-2147417846) -and $attempt -lt 19){Start-Sleep -Milliseconds 100}else{throw}
        }
    }
}
function Collect-LeafData($shape,$result){
    if($shape.Type -eq 6){
        for($n=1;$n -le $shape.GroupItems.Count;$n++){Collect-LeafData ($shape.GroupItems.Item($n)) $result}
        return
    }
    $result.Leaves++
    if($shape.Type -in @(11,13)){$result.Pictures++}
    if($shape.HasTextFrame -eq -1 -and $shape.TextFrame2.HasText -eq -1){
        $value=[string]$shape.TextFrame2.TextRange.Text
        if($value.Length){$result.Texts.Add($value)}
    }
}
function New-Stats{return @{Leaves=0;Pictures=0;Texts=[Collections.Generic.List[string]]::new()}}
function Slide-Stats($slide){
    $r=New-Stats
    foreach($shape in $slide.Shapes){Collect-LeafData $shape $r}
    return $r
}
function Same-Texts($a,$b){
    $aa=@($a | Sort-Object -CaseSensitive)
    $bb=@($b | Sort-Object -CaseSensitive)
    if($aa.Count -ne $bb.Count){return $false}
    for($n=0;$n -lt $aa.Count;$n++){if($aa[$n] -cne $bb[$n]){return $false}}
    return $true
}
try{
    if($prepared.ready_for_apply -ne $true -or @($prepared.pending).Count){throw 'Visual decisions are not complete.'}
    if($state.status -ne 'completed'){throw 'The live drawing must be completed first.'}
    if($meta.host_application -notin @('powerpoint','wps')){throw 'Missing selected host; do not infer one.'}
    foreach($pair in @(@('source_image','source_sha256'),@('vector_preview','vector_preview_sha256'),@('manifest','manifest_sha256'))){
        $hash=File-Hash $prepared.($pair[0])
        if($hash -cne $prepared.($pair[1])){throw 'A reviewed input changed; prepare again.'}
    }
    $app=$null
    $ids=if($meta.host_application -eq 'powerpoint'){@('PowerPoint.Application')}else{@('KWPP.Application','WPP.Application')}
    foreach($id in $ids){try{$app=[Runtime.InteropServices.Marshal]::GetActiveObject($id);break}catch{}}
    if($null -eq $app){throw 'The selected application is not running; no alternate editor will be opened.'}
    $deck=$null
    foreach($candidate in $app.Presentations){
        if($candidate.FullName -ceq $state.presentation_full_name){$deck=$candidate;break}
    }
    if($null -eq $deck){throw 'The exact session presentation is not open; do not attach to another deck.'}
    $source=$deck.Slides.Item([int]$prepared.slide_index)
    $marker='vectomochi_fidelity_'+$source.SlideID
    foreach($slide in $deck.Slides){if($slide.Name.StartsWith($marker)){throw 'A fidelity copy already exists for this source page.'}}
    $canvas=@($prepared.view_box)
    if([math]::Abs(($deck.PageSetup.SlideWidth/$deck.PageSetup.SlideHeight)/($canvas[2]/$canvas[3])-1) -gt .001){
        throw 'The reviewed canvas does not match the native page.'
    }
    $before=Slide-Stats $source
    if($before.Pictures -ne 0){throw 'The source page contains pictures; it cannot be labeled pure vector.'}
    if($source.TimeLine.MainSequence.Count -ne 0 -or $source.TimeLine.InteractiveSequences.Count -ne 0){throw 'Animated source pages are unsupported.'}
    $seen=[Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $plans=[Collections.Generic.List[object]]::new()
    $removed=[Collections.Generic.List[string]]::new()
    foreach($patch in @($prepared.patches)){
        if((File-Hash $patch.asset) -cne $patch.asset_sha256){throw 'A patch changed after review.'}
        $positions=[Collections.Generic.List[int]]::new()
        $targetStats=New-Stats
        foreach($name in @($patch.target_names)){
            if(-not $seen.Add([string]$name)){throw 'One object is registered for multiple replacements.'}
            $matches=@($source.Shapes | Where-Object {$_.Name -ceq $name})
            if($matches.Count -ne 1){throw "Missing or ambiguous top-level icon/group: $name"}
            $shape=$matches[0]
            $positions.Add([int]$shape.ZOrderPosition)
            Collect-LeafData $shape $targetStats
        }
        if($positions.Count -eq 0){throw 'Each replacement needs a named native target.'}
        $ordered=@($positions | Sort-Object)
        if($ordered[-1]-$ordered[0]+1 -ne $ordered.Count){throw 'Group interleaved icon parts before replacement.'}
        if(-not (Same-Texts $targetStats.Texts @($patch.allowed_icon_text))){throw 'Target contains unapproved text; preserve labels and formulas.'}
        foreach($value in $targetStats.Texts){$removed.Add($value)}
        $plans.Add(@{Position=$ordered[0];Patch=$patch})
    }
    $previewWidth=[int][math]::Min(4000,[math]::Max(1000,$canvas[2]*2))
    $previewHeight=[int][math]::Round($previewWidth*$canvas[3]/$canvas[2])
    $beforePath=Join-Path $SessionDir 'fidelity-vector-before.png'
    $page1Path=Join-Path $SessionDir 'fidelity-page-1.png'
    $page2Path=Join-Path $SessionDir 'fidelity-page-2.png'
    Invoke-Native {$source.Export($beforePath,'PNG',$previewWidth,$previewHeight)} | Out-Null
    $copy=Invoke-Native {$source.Duplicate().Item(1)}
    $copy.Name=$marker+'_incomplete'
    foreach($plan in @($plans | Sort-Object Position -Descending)){
        $patch=$plan.Patch
        foreach($name in @($patch.target_names)){Invoke-Native {$copy.Shapes.Item($name).Delete()} | Out-Null}
        $b=@($patch.placement)
        $left=[single](($b[0]-$canvas[0])/$canvas[2]*$deck.PageSetup.SlideWidth)
        $top=[single](($b[1]-$canvas[1])/$canvas[3]*$deck.PageSetup.SlideHeight)
        $width=[single]($b[2]/$canvas[2]*$deck.PageSetup.SlideWidth)
        $height=[single]($b[3]/$canvas[3]*$deck.PageSetup.SlideHeight)
        $picture=Invoke-Native {$copy.Shapes.AddPicture([string]$patch.asset,0,-1,$left,$top,$width,$height)}
        $picture.Name='FIDELITY_PATCH_'+$patch.id
        $picture.AlternativeText='Original-pixel icon crop: '+$patch.id
        $picture.LockAspectRatio=-1
        while($picture.ZOrderPosition -gt $plan.Position){Invoke-Native {$picture.ZOrder(3)} | Out-Null}
    }
    $after=Slide-Stats $source
    $hybrid=Slide-Stats $copy
    if($after.Leaves -ne $before.Leaves -or $after.Pictures -ne 0 -or -not (Same-Texts $after.Texts $before.Texts)){
        throw 'The original vector page changed unexpectedly.'
    }
    $expected=[Collections.Generic.List[string]]::new()
    foreach($value in $before.Texts){$expected.Add($value)}
    foreach($value in $removed){if(-not $expected.Remove($value)){throw 'Text preservation accounting failed.'}}
    if(-not (Same-Texts $hybrid.Texts $expected)){throw 'Non-icon text changed on the fidelity copy.'}
    if($hybrid.Pictures -ne @($prepared.patches).Count){throw 'Unexpected raster count on fidelity page.'}
    Invoke-Native {$source.Export($page1Path,'PNG',$previewWidth,$previewHeight)} | Out-Null
    if((File-Hash $beforePath) -cne (File-Hash $page1Path)){
        throw 'The original vector render changed after duplication.'
    }
    Invoke-Native {$copy.Export($page2Path,'PNG',$previewWidth,$previewHeight)} | Out-Null
    $copy.Name=$marker+'_'+$prepared.review_id
    $deck.Windows.Item(1).Activate()
    $deck.Windows.Item(1).View.GotoSlide($copy.SlideIndex)
    $deck.Windows.Item(1).View.ZoomToFit=-1
    $report=[ordered]@{status='needs_final_visual_review';structural_pass=$true;mode='live';
        host_application=$meta.host_application;presentation_name=$deck.Name;presentation_full_name=$deck.FullName;
        source_slide_index=$source.SlideIndex;fidelity_slide_index=$copy.SlideIndex;patch_count=@($prepared.patches).Count;
        page1_unchanged=$true;page1_picture_count=0;page2_picture_count=$hybrid.Pictures;text_preserved=$true;
        page1_preview=$page1Path;page2_preview=$page2Path;saved_by_helper=$false;presentation_saved=($deck.Saved -eq -1);
        review_id=$prepared.review_id}
    Save-Report $report
}catch{
    $failed=[ordered]@{status='failed';error=$_.Exception.Message;saved_by_helper=$false;partial_copy_slide_id=$null}
    if($null -ne $copy){$failed.partial_copy_slide_id=$copy.SlideID}
    Save-Report $failed
    throw
}
