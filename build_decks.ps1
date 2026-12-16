$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

$root = "C:\Users\ikram\.gemini\antigravity\scratch\educational-video-podcast-deck"
$dataPath = Join-Path $root "slides_data.json"
$data = Get-Content $dataPath -Raw -Encoding UTF8 | ConvertFrom-Json

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
function Write-Utf8($path, $content) {
    $dir = Split-Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    [System.IO.File]::WriteAllText($path, $content, $utf8NoBom)
}
function Esc($s) {
    if ($null -eq $s) { return "" }
    return [System.Security.SecurityElement]::Escape([string]$s)
}
function Emu([double]$inches) {
    return [int64][Math]::Round($inches * 914400)
}

# ==============================================================================
# PART 1: BUILD EDITABLE 14-SLIDE POWERPOINT (.PPTX) WITH SPEAKER NOTES
# ==============================================================================
$stage = Join-Path $root "_pptx_build"
if (Test-Path $stage) { Remove-Item -Recurse -Force $stage }
New-Item -ItemType Directory -Force -Path $stage | Out-Null

# Copy media assets
$mediaDir = Join-Path $stage "ppt\media"
New-Item -ItemType Directory -Force -Path $mediaDir | Out-Null
Copy-Item (Join-Path $root "assets\bg_cover.png") (Join-Path $mediaDir "bg_cover.png")
Copy-Item (Join-Path $root "assets\bg_content.png") (Join-Path $mediaDir "bg_content.png")
Copy-Item (Join-Path $root "assets\hero_mic.png") (Join-Path $mediaDir "hero_mic.png")
Copy-Item (Join-Path $root "assets\brand_mark.png") (Join-Path $mediaDir "brand_mark.png")

$slideCount = $data.slides.Count

# [Content_Types].xml
$ctSlides = ($data.slides | ForEach-Object {
    $n = $_.number
    "  <Override PartName=`"/ppt/slides/slide$n.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.presentationml.slide+xml`"/>`n  <Override PartName=`"/ppt/notesSlides/notesSlide$n.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml`"/>"
}) -join "`n"

$contentTypesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
$ctSlides
</Types>
"@
Write-Utf8 (Join-Path $stage "[Content_Types].xml") $contentTypesXml

# _rels/.rels
$rootRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"@
Write-Utf8 (Join-Path $stage "_rels\.rels") $rootRels

# docProps
$coreXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>$(Esc $data.title)</dc:title>
  <dc:subject>Educational Video &amp; Podcast Production</dc:subject>
  <dc:creator>Antigravity Studio</dc:creator>
</cp:coreProperties>
"@
Write-Utf8 (Join-Path $stage "docProps\core.xml") $coreXml

$appXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Microsoft Office PowerPoint</Application>
  <Slides>$slideCount</Slides>
  <PresentationFormat>Widescreen</PresentationFormat>
</Properties>
"@
Write-Utf8 (Join-Path $stage "docProps\app.xml") $appXml

# theme1.xml
$themeXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="PodcastStudioPink">
  <a:themeElements>
    <a:clrScheme name="PodcastStudioPink">
      <a:dk1><a:srgbClr val="111111"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="333338"/></a:dk2>
      <a:lt2><a:srgbClr val="FAF7F9"/></a:lt2>
      <a:accent1><a:srgbClr val="EA488E"/></a:accent1>
      <a:accent2><a:srgbClr val="F7B9D7"/></a:accent2>
      <a:accent3><a:srgbClr val="111111"/></a:accent3>
      <a:accent4><a:srgbClr val="9E989B"/></a:accent4>
      <a:accent5><a:srgbClr val="FADCEB"/></a:accent5>
      <a:accent6><a:srgbClr val="D94083"/></a:accent6>
      <a:hlink><a:srgbClr val="EA488E"/></a:hlink>
      <a:folHlink><a:srgbClr val="9E989B"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="StudioSans">
      <a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="StudioFmt">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>
"@
Write-Utf8 (Join-Path $stage "ppt\theme\theme1.xml") $themeXml

# slideMaster1.xml & rels
$slideMasterXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="lt1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lstStyle/></p:titleStyle>
    <p:bodyStyle><a:lstStyle/></p:bodyStyle>
    <p:otherStyle><a:lstStyle/></p:otherStyle>
  </p:txStyles>
</p:sldMaster>
"@
Write-Utf8 (Join-Path $stage "ppt\slideMasters\slideMaster1.xml") $slideMasterXml

$slideMasterRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>
"@
Write-Utf8 (Join-Path $stage "ppt\slideMasters\_rels\slideMaster1.xml.rels") $slideMasterRels

# slideLayout1.xml (Blank layout) & rels
$slideLayoutXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>
"@
Write-Utf8 (Join-Path $stage "ppt\slideLayouts\slideLayout1.xml") $slideLayoutXml

$slideLayoutRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>
"@
Write-Utf8 (Join-Path $stage "ppt\slideLayouts\_rels\slideLayout1.xml.rels") $slideLayoutRels

# notesMaster1.xml & rels
$notesMasterXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="4572000"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t/></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
</p:notesMaster>
"@
Write-Utf8 (Join-Path $stage "ppt\notesMasters\notesMaster1.xml") $notesMasterXml

$notesMasterRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>
"@
Write-Utf8 (Join-Path $stage "ppt\notesMasters\_rels\notesMaster1.xml.rels") $notesMasterRels

# DrawingML shape builders
$script:shapeId = 10
function NextId() { $script:shapeId++; return $script:shapeId }

function Make-Pic($rId, $x, $y, $w, $h, $name) {
    $id = NextId
    return @"
      <p:pic>
        <p:nvPicPr><p:cNvPr id="$id" name="$(Esc $name)"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="$rId"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="$(Emu $x)" y="$(Emu $y)"/><a:ext cx="$(Emu $w)" cy="$(Emu $h)"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>
"@
}

function Make-Shape($geom, $x, $y, $w, $h, $fillHex, $borderHex, $borderPt, $shadow, $avAdj, $paragraphsXml) {
    $id = NextId
    $fillXml = if ($fillHex) { "<a:solidFill><a:srgbClr val=`"$fillHex`"/></a:solidFill>" } else { "<a:noFill/>" }
    $lnXml = if ($borderHex) {
        $bw = [int]([double]$borderPt * 12700)
        "<a:ln w=`"$bw`"><a:solidFill><a:srgbClr val=`"$borderHex`"/></a:solidFill></a:ln>"
    } else { "<a:ln><a:noFill/></a:ln>" }
    $effXml = if ($shadow) {
        "<a:effectLst><a:outerShdw blurRad=`"152400`" dist=`"50800`" dir=`"5400000`" algn=`"tl`"><a:srgbClr val=`"886677`"><a:alpha val=`"16000`"/></a:srgbClr></a:outerShdw></a:effectLst>"
    } else { "" }
    $avXml = if ($null -ne $avAdj) { "<a:avLst><a:gd name=`"adj`" fmla=`"val $avAdj`"/></a:avLst>" } else { "<a:avLst/>" }
    $txXml = if ($paragraphsXml) {
        "<p:txBody><a:bodyPr wrap=`"square`" lIns=`"108000`" tIns=`"72000`" rIns=`"108000`" bIns=`"72000`" anchor=`"t`"/><a:lstStyle/>$paragraphsXml</p:txBody>"
    } else {
        "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang=`"en-US`"/></a:p></p:txBody>"
    }
    return @"
      <p:sp>
        <p:nvSpPr><p:cNvPr id="$id" name="Shape$id"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="$(Emu $x)" y="$(Emu $y)"/><a:ext cx="$(Emu $w)" cy="$(Emu $h)"/></a:xfrm>
          <a:prstGeom prst="$geom">$avXml</a:prstGeom>
          $fillXml
          $lnXml
          $effXml
        </p:spPr>
        $txXml
      </p:sp>
"@
}

function Make-Para($text, $szPt, $colorHex, $bold, $align, $spaceAfterPt, $linePct) {
    $sz = [int]($szPt * 100)
    $bAttr = if ($bold) { " b=`"1`"" } else { " b=`"0`"" }
    $algn = if ($align) { $align } else { "l" }
    $spcAft = if ($spaceAfterPt) { "<a:spcAft><a:spcPts val=`"$([int]($spaceAfterPt * 100))`"/></a:spcAft>" } else { "" }
    $lnSpc = if ($linePct) { "<a:lnSpc><a:spcPct val=`"$($linePct * 1000)`"/></a:lnSpc>" } else { "" }
    $lines = ($text -split "`n")
    $out = ""
    foreach ($line in $lines) {
        $out += "<a:p><a:pPr algn=`"$algn`">$lnSpc$spcAft</a:pPr><a:r><a:rPr lang=`"en-US`" sz=`"$sz`"$bAttr><a:solidFill><a:srgbClr val=`"$colorHex`"/></a:solidFill><a:latin typeface=`"Segoe UI`"/></a:rPr><a:t>$(Esc $line)</a:t></a:r></a:p>"
    }
    return $out
}

function Make-TextBox($x, $y, $w, $h, $paragraphsXml, $anchor="t", $padLR=0.04, $padTB=0.02) {
    $id = NextId
    $li = [int]($padLR * 914400)
    $ti = [int]($padTB * 914400)
    return @"
      <p:sp>
        <p:nvSpPr><p:cNvPr id="$id" name="TextBox$id"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="$(Emu $x)" y="$(Emu $y)"/><a:ext cx="$(Emu $w)" cy="$(Emu $h)"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square" lIns="$li" tIns="$ti" rIns="$li" bIns="$ti" anchor="$anchor"/>
          <a:lstStyle/>
          $paragraphsXml
        </p:txBody>
      </p:sp>
"@
}

function Make-ContentHeader($slide) {
    $numStr = "{0:D2} / {1:D2}" -f [int]$slide.number, $slideCount
    $parts = @()
    # Brand mark top-left (rId2)
    $parts += Make-Pic "rId2" 0.72 0.42 0.76 0.43 "BrandMark"
    # Kicker pill
    $parts += Make-Shape "roundRect" 1.62 0.45 2.75 0.36 "FFFFFF" "F5C1DA" 1.0 $false 50000 $null
    $parts += Make-TextBox 1.66 0.46 2.67 0.34 (Make-Para ($slide.kicker.ToUpper()) 10.5 "EA488E" $true "ctr" 0 100) "ctr"
    # Slide counter pill top-right
    $parts += Make-Shape "roundRect" 11.45 0.45 1.15 0.36 "111111" $null 0 $false 50000 $null
    $parts += Make-TextBox 11.45 0.45 1.15 0.36 (Make-Para $numStr 10.5 "FFFFFF" $true "ctr" 0 100) "ctr"
    # Title & Subtitle
    $parts += Make-TextBox 0.72 1.02 11.88 0.62 (Make-Para $slide.title 27 "111111" $true "l" 0 105) "t"
    $parts += Make-TextBox 0.72 1.64 11.50 0.44 (Make-Para $slide.subtitle 13.5 "4D494E" $false "l" 0 115) "t"
    return ($parts -join "`n")
}

# Build each slide XML + notesSlide XML
$sldIdListXml = @()
$presRelsXml = @(
    '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
    '  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>',
    '  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
)

foreach ($s in $data.slides) {
    $n = [int]$s.number
    $script:shapeId = 10
    $elements = @()
    $bgFile = if ($s.layout -eq "cover" -or $s.layout -eq "closing") { "../media/bg_cover.png" } else { "../media/bg_content.png" }

    # Full-bleed background image (rId1)
    $elements += Make-Pic "rId1" 0 0 13.3333 7.5 "StudioBackground"

    switch ($s.layout) {
        "cover" {
            # Brand mark + kicker pill
            $elements += Make-Pic "rId2" 0.90 0.95 1.75 1.00 "BrandMark"
            $elements += Make-Shape "roundRect" 2.85 1.24 2.75 0.40 "FFFFFF" "F3B7D3" 1.0 $true 50000 $null
            $elements += Make-TextBox 2.85 1.24 2.75 0.40 (Make-Para ($s.kicker.ToUpper()) 10.5 "EA488E" $true "ctr" 0 100) "ctr"

            # Lowercase geometric display title inspired by Pinterest pin ("end month")
            $elements += Make-TextBox 0.90 2.15 6.80 2.55 (Make-Para $s.title 46 "EA488E" $true "l" 0 92) "t"
            $elements += Make-TextBox 0.90 4.78 6.45 0.95 (Make-Para $s.subtitle 15 "2A282B" $false "l" 0 125) "t"

            # 3 meta pills
            $mx = 0.90
            foreach ($m in $s.meta) {
                $pw = 2.05
                $elements += Make-Shape "roundRect" $mx 5.95 $pw 0.44 "FFFFFF" "F5C1DA" 1.0 $true 50000 $null
                $elements += Make-TextBox $mx 5.95 $pw 0.44 (Make-Para $m 11 "111111" $true "ctr" 0 100) "ctr"
                $mx += ($pw + 0.18)
            }

            # Right hero scalloped mic badge (rId3)
            $elements += Make-Pic "rId3" 7.75 1.25 4.85 4.85 "HeroMicBadge"
        }

        "three_cards" {
            $elements += Make-ContentHeader $s
            $cx = 0.72
            $cw = 3.74
            $gap = 0.33
            for ($i = 0; $i -lt $s.cards.Count; $i++) {
                $c = $s.cards[$i]
                $accent = if ($i -eq 1) { "111111" } else { "EA488E" }
                $elements += Make-Shape "roundRect" $cx 2.32 $cw 4.35 "FFFFFF" "F4C7DC" 1.25 $true 8000 $null
                # Top accent bar
                $elements += Make-Shape "roundRect" ($cx + 0.28) 2.60 1.28 0.38 $accent $null 0 $false 50000 $null
                $elements += Make-TextBox ($cx + 0.28) 2.60 1.28 0.38 (Make-Para $c.badge 11 "FFFFFF" $true "ctr" 0 100) "ctr"
                # Heading & body
                $elements += Make-TextBox ($cx + 0.28) 3.18 ($cw - 0.56) 0.85 (Make-Para $c.heading 18 "111111" $true "l" 0 112) "t"
                $elements += Make-TextBox ($cx + 0.28) 4.10 ($cw - 0.56) 2.10 (Make-Para $c.body 14 "423F44" $false "l" 0 132) "t"
                # Bottom decorative accent pill
                $elements += Make-Shape "roundRect" ($cx + 0.28) 6.36 ($cw - 0.56) 0.08 $accent $null 0 $false 50000 $null
                $cx += ($cw + $gap)
            }
        }

        "comparison" {
            $elements += Make-ContentHeader $s
            $cols = @(
                @{ Data = $s.left;  X = 0.72; TagBg = "EA488E"; CardBg = "FFFFFF"; TitleCol = "111111"; BodyCol = "3C393E"; Border = "F4C7DC" },
                @{ Data = $s.right; X = 6.86; TagBg = "111111"; CardBg = "FFFFFF"; TitleCol = "111111"; BodyCol = "3C393E"; Border = "D8D2D6" }
            )
            foreach ($col in $cols) {
                $d = $col.Data
                $elements += Make-Shape "roundRect" $col.X 2.26 5.75 3.92 $col.CardBg $col.Border 1.25 $true 6500 $null
                $elements += Make-Shape "roundRect" ($col.X + 0.30) 2.52 1.55 0.38 $col.TagBg $null 0 $false 50000 $null
                $elements += Make-TextBox ($col.X + 0.30) 2.52 1.55 0.38 (Make-Para $d.tag 11 "FFFFFF" $true "ctr" 0 100) "ctr"
                $elements += Make-TextBox ($col.X + 0.30) 3.04 5.15 0.48 (Make-Para $d.heading 17 $col.TitleCol $true "l" 0 110) "t"

                $py = 3.60
                foreach ($pt in $d.points) {
                    $elements += Make-Shape "ellipse" ($col.X + 0.32) ($py + 0.08) 0.14 0.14 $col.TagBg $null 0 $false $null $null
                    $elements += Make-TextBox ($col.X + 0.56) $py 4.90 0.54 (Make-Para $pt 13 $col.BodyCol $false "l" 0 122) "t"
                    $py += 0.60
                }
            }
            # Footer Pro Tip bar
            $elements += Make-Shape "roundRect" 0.72 6.36 11.89 0.58 "111111" $null 0 $true 25000 $null
            $elements += Make-Shape "ellipse" 0.96 6.57 0.16 0.16 "EA488E" $null 0 $false $null $null
            $elements += Make-TextBox 1.24 6.38 11.15 0.54 (Make-Para $s.footerNote 12.5 "FFFFFF" $false "l" 0 110) "ctr"
        }

        "steps_4" {
            $elements += Make-ContentHeader $s
            $positions = @(
                @{ X = 0.72; Y = 2.30; Accent = "EA488E" },
                @{ X = 6.86; Y = 2.30; Accent = "111111" },
                @{ X = 0.72; Y = 4.62; Accent = "111111" },
                @{ X = 6.86; Y = 4.62; Accent = "EA488E" }
            )
            for ($i = 0; $i -lt $s.items.Count; $i++) {
                $it = $s.items[$i]
                $p = $positions[$i]
                $elements += Make-Shape "roundRect" $p.X $p.Y 5.75 2.08 "FFFFFF" "F3C5DB" 1.25 $true 8000 $null
                $elements += Make-Shape "ellipse" ($p.X + 0.28) ($p.Y + 0.34) 0.76 0.76 $p.Accent $null 0 $false $null $null
                $elements += Make-TextBox ($p.X + 0.28) ($p.Y + 0.34) 0.76 0.76 (Make-Para $it.num 18 "FFFFFF" $true "ctr" 0 100) "ctr"
                $elements += Make-TextBox ($p.X + 1.22) ($p.Y + 0.30) 4.25 0.45 (Make-Para $it.heading 17.5 "111111" $true "l" 0 110) "t"
                $elements += Make-TextBox ($p.X + 1.22) ($p.Y + 0.80) 4.25 1.10 (Make-Para $it.body 13.5 "423F44" $false "l" 0 128) "t"
            }
        }

        "timeline" {
            $elements += Make-ContentHeader $s
            # Horizontal connector line behind cards
            $elements += Make-Shape "roundRect" 1.10 3.00 11.10 0.06 "EA488E" $null 0 $false 50000 $null
            $tx = 0.72
            $tw = 2.75
            $gap = 0.30
            for ($i = 0; $i -lt $s.stages.Count; $i++) {
                $st = $s.stages[$i]
                $pillCol = if ($i % 2 -eq 0) { "EA488E" } else { "111111" }
                $elements += Make-Shape "roundRect" $tx 2.40 $tw 4.22 "FFFFFF" "F3C5DB" 1.25 $true 9000 $null
                # Time pill
                $elements += Make-Shape "roundRect" ($tx + 0.24) 2.70 ($tw - 0.48) 0.40 $pillCol $null 0 $false 50000 $null
                $elements += Make-TextBox ($tx + 0.24) 2.70 ($tw - 0.48) 0.40 (Make-Para $st.time 11 "FFFFFF" $true "ctr" 0 100) "ctr"
                # Step number subtle watermark
                $elements += Make-TextBox ($tx + 0.24) 3.24 ($tw - 0.48) 0.55 (Make-Para ("0" + ($i + 1)) 24 "F4C1DA" $true "l" 0 100) "t"
                # Heading + body
                $elements += Make-TextBox ($tx + 0.24) 3.82 ($tw - 0.48) 0.62 (Make-Para $st.heading 16.5 "111111" $true "l" 0 112) "t"
                $elements += Make-TextBox ($tx + 0.24) 4.48 ($tw - 0.48) 1.90 (Make-Para $st.body 13 "423F44" $false "l" 0 130) "t"
                $tx += ($tw + $gap)
            }
        }

        "two_col_checklist" {
            $elements += Make-ContentHeader $s
            $cols = @(
                @{ Title = $s.leftTitle;  Items = $s.leftItems;  X = 0.72; HdCol = "EA488E" },
                @{ Title = $s.rightTitle; Items = $s.rightItems; X = 6.86; HdCol = "111111" }
            )
            foreach ($col in $cols) {
                $elements += Make-Shape "roundRect" $col.X 2.28 5.75 4.48 "FFFFFF" "F3C5DB" 1.25 $true 6500 $null
                $elements += Make-Shape "roundRect" ($col.X + 0.28) 2.54 5.19 0.52 $col.HdCol $null 0 $false 20000 $null
                $elements += Make-TextBox ($col.X + 0.44) 2.54 4.88 0.52 (Make-Para $col.Title 15.5 "FFFFFF" $true "l" 0 100) "ctr"

                $iy = 3.28
                foreach ($line in $col.Items) {
                    $elements += Make-Shape "ellipse" ($col.X + 0.30) ($iy + 0.08) 0.24 0.24 "FADCEB" "EA488E" 1.0 $false $null $null
                    $elements += Make-TextBox ($col.X + 0.30) ($iy + 0.06) 0.24 0.26 (Make-Para "✓" 9.5 "EA488E" $true "ctr" 0 100) "ctr" 0 0
                    $elements += Make-TextBox ($col.X + 0.66) $iy 4.82 0.72 (Make-Para $line 13 "333036" $false "l" 0 124) "t"
                    $iy += 0.84
                }
            }
        }

        "highlight_grid" {
            $elements += Make-ContentHeader $s
            $positions = @(
                @{ X = 0.72; Y = 2.30; Bar = "EA488E" },
                @{ X = 6.86; Y = 2.30; Bar = "111111" },
                @{ X = 0.72; Y = 4.62; Bar = "111111" },
                @{ X = 6.86; Y = 4.62; Bar = "EA488E" }
            )
            for ($i = 0; $i -lt $s.items.Count; $i++) {
                $it = $s.items[$i]
                $p = $positions[$i]
                $elements += Make-Shape "roundRect" $p.X $p.Y 5.75 2.08 "FFFFFF" "F3C5DB" 1.25 $true 8000 $null
                $elements += Make-Shape "roundRect" ($p.X + 0.24) ($p.Y + 0.30) 0.12 1.48 $p.Bar $null 0 $false 50000 $null
                $elements += Make-TextBox ($p.X + 0.56) ($p.Y + 0.28) 4.90 0.48 (Make-Para $it.heading 18 "111111" $true "l" 0 110) "t"
                $elements += Make-TextBox ($p.X + 0.56) ($p.Y + 0.82) 4.90 1.08 (Make-Para $it.body 13.5 "423F44" $false "l" 0 130) "t"
            }
        }

        "closing" {
            # Left lockup echoing Slide 1 & Pinterest final frame
            $elements += Make-Pic "rId2" 0.85 1.05 1.85 1.06 "BrandMark"
            $elements += Make-TextBox 0.85 2.32 5.40 1.90 (Make-Para $s.title 46 "EA488E" $true "l" 0 92) "t"
            $elements += Make-TextBox 0.85 4.30 5.20 0.90 (Make-Para $s.subtitle 15 "2A282B" $false "l" 0 125) "t"
            $elements += Make-Shape "roundRect" 0.85 5.48 5.20 0.62 "111111" $null 0 $true 25000 $null
            $elements += Make-TextBox 0.95 5.48 5.00 0.62 (Make-Para $s.cta 12.5 "FFFFFF" $true "ctr" 0 100) "ctr"

            # Right 5-point Launch Checklist Card + small mic badge
            $elements += Make-Shape "roundRect" 6.55 1.15 5.95 5.35 "FFFFFF" "F4C7DC" 1.5 $true 7000 $null
            $elements += Make-Shape "roundRect" 6.90 1.45 2.50 0.40 "EA488E" $null 0 $false 50000 $null
            $elements += Make-TextBox 6.90 1.45 2.50 0.40 (Make-Para "LAUNCH CHECKLIST" 11 "FFFFFF" $true "ctr" 0 100) "ctr"

            $cy = 2.15
            foreach ($chk in $s.checklist) {
                $elements += Make-Shape "roundRect" 6.90 $cy 5.25 0.68 "FAF4F7" "F4D4E4" 1.0 $false 16000 $null
                $elements += Make-TextBox 7.12 $cy 4.85 0.68 (Make-Para $chk 14 "111111" $true "l" 0 105) "ctr"
                $cy += 0.82
            }

            # Floating small mic badge top-right of checklist card (rId3)
            $elements += Make-Pic "rId3" 11.15 0.55 1.65 1.65 "MiniMicBadge"
        }
    }

    $slideXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
$($elements -join "`n")
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>
"@
    Write-Utf8 (Join-Path $stage "ppt\slides\slide$n.xml") $slideXml

    # Slide rels
    $sRels = @(
        "  <Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"$bgFile`"/>",
        "  <Relationship Id=`"rId2`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"../media/brand_mark.png`"/>"
    )
    if ($s.layout -eq "cover" -or $s.layout -eq "closing") {
        $sRels += "  <Relationship Id=`"rId3`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"../media/hero_mic.png`"/>"
        $sRels += "  <Relationship Id=`"rId4`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout`" Target=`"../slideLayouts/slideLayout1.xml`"/>"
        $sRels += "  <Relationship Id=`"rId5`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide`" Target=`"../notesSlides/notesSlide$n.xml`"/>"
    } else {
        $sRels += "  <Relationship Id=`"rId3`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout`" Target=`"../slideLayouts/slideLayout1.xml`"/>"
        $sRels += "  <Relationship Id=`"rId4`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide`" Target=`"../notesSlides/notesSlide$n.xml`"/>"
    }
    $slideRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
$($sRels -join "`n")
</Relationships>
"@
    Write-Utf8 (Join-Path $stage "ppt\slides\_rels\slide$n.xml.rels") $slideRelsXml

    # Speaker Notes Slide
    $notesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/><a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>$(Esc $s.script)</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>
"@
    Write-Utf8 (Join-Path $stage "ppt\notesSlides\notesSlide$n.xml") $notesXml

    $notesRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide$n.xml"/>
</Relationships>
"@
    Write-Utf8 (Join-Path $stage "ppt\notesSlides\_rels\notesSlide$n.xml.rels") $notesRelsXml

    $presRId = "rId$($n + 3)"
    $sldId = 255 + $n
    $sldIdListXml += "    <p:sldId id=`"$sldId`" r:id=`"$presRId`"/>"
    $presRelsXml += "  <Relationship Id=`"$presRId`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide`" Target=`"slides/slide$n.xml`"/>"
}

# presentation.xml & rels
$presentationXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>
  <p:sldIdLst>
$($sldIdListXml -join "`n")
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>
"@
Write-Utf8 (Join-Path $stage "ppt\presentation.xml") $presentationXml

$presRelsFile = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
$($presRelsXml -join "`n")
</Relationships>
"@
Write-Utf8 (Join-Path $stage "ppt\_rels\presentation.xml.rels") $presRelsFile

$pptxOut = Join-Path $root "Create_Educational_Video_or_Podcast.pptx"
if (Test-Path $pptxOut) { Remove-Item -Force $pptxOut }
[System.IO.Compression.ZipFile]::CreateFromDirectory($stage, $pptxOut, [System.IO.Compression.CompressionLevel]::Optimal, $false)
Remove-Item -Recurse -Force $stage
Write-Output "Generated PPTX: $pptxOut"

# ==============================================================================
# PART 2: BUILD MARKDOWN SPEAKER SCRIPT FILE
# ==============================================================================
$md = New-Object System.Text.StringBuilder
[void]$md.AppendLine("# Slide-by-Slide Presenter Script: Create an Educational Video or Podcast")
[void]$md.AppendLine("")
[void]$md.AppendLine("**Language:** English | **Slides:** $slideCount | **Estimated Speaking Time:** ~10–12 minutes")
[void]$md.AppendLine("")
[void]$md.AppendLine("---")
[void]$md.AppendLine("")
foreach ($s in $data.slides) {
    $cleanTitle = ($s.title -replace "`n", " ")
    [void]$md.AppendLine("## Slide $($s.number): $cleanTitle")
    [void]$md.AppendLine("*Section:* $($s.kicker)")
    [void]$md.AppendLine("")
    [void]$md.AppendLine("> $($s.script)")
    [void]$md.AppendLine("")
}
$mdOut = Join-Path $root "slide_script.md"
Write-Utf8 $mdOut ($md.ToString())
Write-Output "Generated Script MD: $mdOut"

# ==============================================================================
# PART 3: BUILD INTERACTIVE HTML PRESENTATION (WITH SCRIPT DRAWER & PRINT PDF)
# ==============================================================================
$slidesJson = $data.slides | ConvertTo-Json -Depth 10 -Compress
$htmlTemplate = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Create an Educational Video or Podcast — 14-Slide Deck</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>
  :root {
    --hot-pink: #EA488E;
    --soft-pink: #FADCEB;
    --blush-pink: #F7B9D7;
    --jet-black: #111111;
    --taupe: #9E989B;
    --card-border: #F4C7DC;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: 'Poppins', 'Segoe UI', system-ui, sans-serif;
    background: #1B191C;
    color: var(--jet-black);
    min-height: 100vh;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    padding: 18px;
  }
  .toolbar {
    width: 100%;
    max-width: 1200px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    color: #fff;
    margin-bottom: 12px;
    gap: 12px;
    flex-wrap: wrap;
  }
  .toolbar-left { display: flex; align-items: center; gap: 10px; font-weight: 600; font-size: 14px; }
  .toolbar-badge {
    background: var(--hot-pink); color: #fff; padding: 4px 12px; border-radius: 999px; font-size: 12px; font-weight: 700;
  }
  .toolbar-btns { display: flex; align-items: center; gap: 8px; }
  button.ctrl {
    background: #2C292E; color: #fff; border: 1px solid rgba(255,255,255,0.14);
    padding: 8px 14px; border-radius: 999px; cursor: pointer; font-family: inherit;
    font-size: 13px; font-weight: 600; transition: all .18s ease;
  }
  button.ctrl:hover { background: var(--hot-pink); border-color: var(--hot-pink); }
  button.ctrl.active { background: var(--hot-pink); border-color: var(--hot-pink); }

  .stage-wrap {
    width: 100%;
    max-width: 1200px;
    display: grid;
    grid-template-columns: 1fr;
    gap: 14px;
  }
  .stage-wrap.with-script { grid-template-columns: 1fr 340px; }

  .slide-frame {
    width: 100%;
    aspect-ratio: 16 / 9;
    border-radius: 22px;
    overflow: hidden;
    position: relative;
    box-shadow: 0 28px 65px rgba(0,0,0,0.45);
    background-size: cover;
    background-position: center;
    padding: 3.4% 5.2%;
    display: flex;
    flex-direction: column;
  }
  .bg-cover { background-image: url('assets/bg_cover.png'); }
  .bg-content { background-image: url('assets/bg_content.png'); }

  .header-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 1.6%;
  }
  .header-left { display: flex; align-items: center; gap: 14px; }
  .brand-mini { height: 34px; width: auto; }
  .kicker-pill {
    background: #fff; border: 1.5px solid #F5C1DA; color: var(--hot-pink);
    font-size: 11px; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase;
    padding: 5px 14px; border-radius: 999px;
  }
  .num-pill {
    background: var(--jet-black); color: #fff; font-size: 12px; font-weight: 700;
    padding: 6px 14px; border-radius: 999px;
  }
  h1.slide-title {
    font-size: clamp(22px, 2.5vw, 34px);
    font-weight: 800; color: var(--jet-black); line-height: 1.12; margin-bottom: 6px;
  }
  p.slide-sub {
    font-size: clamp(12px, 1.2vw, 16px);
    color: #4D494E; margin-bottom: 2.2%;
  }

  /* Cover */
  .cover-grid {
    flex: 1; display: grid; grid-template-columns: 1.25fr 0.9fr; align-items: center; gap: 24px;
  }
  .cover-brand { display: flex; align-items: center; gap: 16px; margin-bottom: 18px; }
  .cover-brand img { height: 68px; }
  .cover-title {
    font-size: clamp(32px, 4.2vw, 56px); font-weight: 800; color: var(--hot-pink);
    line-height: 0.96; letter-spacing: -0.03em; margin-bottom: 18px; white-space: pre-line;
  }
  .cover-sub { font-size: clamp(13px, 1.3vw, 18px); color: #2A282B; line-height: 1.45; margin-bottom: 24px; max-width: 92%; }
  .meta-row { display: flex; gap: 10px; flex-wrap: wrap; }
  .meta-pill {
    background: #fff; border: 1.5px solid #F5C1DA; padding: 8px 16px; border-radius: 999px;
    font-size: 12.5px; font-weight: 700; box-shadow: 0 8px 20px rgba(234,72,142,0.12);
  }
  .hero-mic { display: flex; justify-content: center; align-items: center; }
  .hero-mic img {
    width: min(88%, 390px); height: auto;
    filter: drop-shadow(0 18px 34px rgba(130,45,86,0.22));
    animation: floatMic 4.5s ease-in-out infinite;
  }
  @keyframes floatMic { 0%, 100% { transform: translateY(0); } 50% { transform: translateY(-8px); } }

  /* Layouts */
  .cards-3 { flex: 1; display: grid; grid-template-columns: repeat(3, 1fr); gap: 20px; }
  .card {
    background: #fff; border: 1.5px solid var(--card-border); border-radius: 20px;
    padding: 24px 22px; display: flex; flex-direction: column;
    box-shadow: 0 12px 28px rgba(150,95,125,0.10);
  }
  .badge-pill {
    display: inline-block; align-self: flex-start; padding: 5px 14px; border-radius: 999px;
    color: #fff; font-size: 11px; font-weight: 700; letter-spacing: 0.05em; margin-bottom: 16px;
  }
  .bg-pink { background: var(--hot-pink); }
  .bg-black { background: var(--jet-black); }
  .card h3 { font-size: clamp(15px, 1.5vw, 20px); font-weight: 700; margin-bottom: 10px; line-height: 1.22; }
  .card p { font-size: clamp(12px, 1.1vw, 15px); color: #444046; line-height: 1.52; flex: 1; }
  .card-bar { height: 6px; border-radius: 999px; margin-top: 14px; }

  .comp-wrap { flex: 1; display: flex; flex-direction: column; gap: 14px; }
  .comp-cols { flex: 1; display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }
  .comp-list { list-style: none; display: flex; flex-direction: column; gap: 11px; margin-top: 10px; }
  .comp-list li { display: flex; align-items: flex-start; gap: 10px; font-size: clamp(11.5px, 1.05vw, 14px); color: #3A373C; line-height: 1.4; }
  .dot { width: 10px; height: 10px; border-radius: 50%; margin-top: 5px; flex-shrink: 0; }
  .footer-bar {
    background: var(--jet-black); color: #fff; border-radius: 999px; padding: 12px 20px;
    display: flex; align-items: center; gap: 12px; font-size: clamp(11px, 1vw, 13.5px); font-weight: 500;
  }

  .grid-2x2 { flex: 1; display: grid; grid-template-columns: 1fr 1fr; grid-template-rows: 1fr 1fr; gap: 18px; }
  .step-card {
    background: #fff; border: 1.5px solid var(--card-border); border-radius: 20px; padding: 20px 22px;
    display: flex; align-items: flex-start; gap: 18px; box-shadow: 0 10px 24px rgba(150,95,125,0.09);
  }
  .step-circle {
    width: 52px; height: 52px; border-radius: 50%; color: #fff; font-weight: 800; font-size: 18px;
    display: flex; align-items: center; justify-content: center; flex-shrink: 0;
  }

  .timeline-4 { flex: 1; display: grid; grid-template-columns: repeat(4, 1fr); gap: 16px; position: relative; }
  .t-card {
    background: #fff; border: 1.5px solid var(--card-border); border-radius: 20px; padding: 20px 18px;
    display: flex; flex-direction: column; box-shadow: 0 10px 24px rgba(150,95,125,0.09);
  }
  .t-num { font-size: 26px; font-weight: 800; color: #F4C1DA; margin: 4px 0 6px; }

  .check-strip {
    color: #fff; font-weight: 700; font-size: 16px; padding: 10px 16px; border-radius: 12px; margin-bottom: 14px;
  }
  .check-item { display: flex; align-items: flex-start; gap: 10px; margin-bottom: 12px; font-size: clamp(11.5px, 1.05vw, 14px); color: #333036; }
  .chk-ico {
    width: 22px; height: 22px; border-radius: 50%; background: var(--soft-pink); border: 1.5px solid var(--hot-pink);
    color: var(--hot-pink); font-weight: 800; font-size: 12px; display: flex; align-items: center; justify-content: center; flex-shrink: 0; margin-top: 1px;
  }

  .hl-card {
    background: #fff; border: 1.5px solid var(--card-border); border-radius: 20px; padding: 20px 22px;
    display: flex; gap: 16px; box-shadow: 0 10px 24px rgba(150,95,125,0.09);
  }
  .hl-bar { width: 8px; border-radius: 999px; flex-shrink: 0; }

  .closing-grid { flex: 1; display: grid; grid-template-columns: 0.95fr 1.05fr; gap: 28px; align-items: center; }
  .closing-box {
    background: #fff; border: 2px solid var(--card-border); border-radius: 24px; padding: 26px;
    position: relative; box-shadow: 0 16px 36px rgba(150,95,125,0.14);
  }
  .closing-mini-mic { position: absolute; top: -28px; right: -22px; width: 100px; }
  .chk-row {
    background: #FAF4F7; border: 1px solid #F4D4E4; border-radius: 12px;
    padding: 12px 16px; font-weight: 700; font-size: 14px; margin-top: 10px;
  }

  /* Script drawer */
  .script-panel {
    background: #252227; color: #F5F2F6; border-radius: 20px; padding: 20px;
    display: none; flex-direction: column; gap: 10px; border: 1px solid rgba(255,255,255,0.1);
  }
  .stage-wrap.with-script .script-panel { display: flex; }
  .script-panel h4 { color: var(--hot-pink); font-size: 13px; text-transform: uppercase; letter-spacing: 0.08em; }
  .script-panel p { font-size: 14px; line-height: 1.68; color: #E8E3EA; }

  .dots-nav { display: flex; gap: 6px; margin-top: 12px; flex-wrap: wrap; justify-content: center; }
  .dot-btn {
    width: 28px; height: 8px; border-radius: 999px; border: none; background: rgba(255,255,255,0.22);
    cursor: pointer; transition: all .18s ease;
  }
  .dot-btn.active { background: var(--hot-pink); width: 42px; }

  @page { size: 13.333in 7.5in; margin: 0; }
  #printDeck { display: none; }
  @media print {
    body { background: #fff; padding: 0; display: block; }
    .toolbar, .dots-nav, .stage-wrap { display: none !important; }
    #printDeck { display: block !important; }
    #printDeck .slide-frame { width: 13.333in; height: 7.5in; box-shadow: none; border-radius: 0; page-break-after: always; break-after: page; margin: 0; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  }
</style>
</head>
<body>
  <div class="toolbar">
    <div class="toolbar-left">
      <span class="toolbar-badge">14 SLIDES</span>
      <span>Create an Educational Video or Podcast</span>
    </div>
    <div class="toolbar-btns">
      <button class="ctrl" onclick="prevSlide()">← Prev</button>
      <button class="ctrl" onclick="nextSlide()">Next →</button>
      <button class="ctrl active" id="btnScript" onclick="toggleScript()">Presenter Script</button>
      <button class="ctrl" onclick="window.print()">Print / Save PDF</button>
    </div>
  </div>

  <div class="stage-wrap with-script" id="stageWrap">
    <div id="slideRoot"></div>
    <aside class="script-panel">
      <h4>Presenter Script — Slide <span id="scriptNum">1</span></h4>
      <p id="scriptText"></p>
    </aside>
  </div>
  <div class="dots-nav" id="dotsNav"></div>
  <div id="printDeck"></div>

<script>
const SLIDES = __SLIDES_JSON__;
let idx = 0;

function esc(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

function headerHtml(s) {
  const num = String(s.number).padStart(2,'0') + ' / ' + String(SLIDES.length).padStart(2,'0');
  return `
    <div class="header-row">
      <div class="header-left">
        <img class="brand-mini" src="assets/brand_mark.png" alt="Brand Mark" />
        <span class="kicker-pill">${esc(s.kicker)}</span>
      </div>
      <span class="num-pill">${num}</span>
    </div>
    <h1 class="slide-title">${esc(s.title)}</h1>
    <p class="slide-sub">${esc(s.subtitle)}</p>`;
}

function buildSlideMarkup(s) {
  const isCoverStyle = s.layout === 'cover' || s.layout === 'closing';
  let inner = '';

  if (s.layout === 'cover') {
    inner = `
      <div class="cover-grid">
        <div>
          <div class="cover-brand">
            <img src="assets/brand_mark.png" alt="Logo" />
            <span class="kicker-pill">${esc(s.kicker)}</span>
          </div>
          <div class="cover-title">${esc(s.title)}</div>
          <p class="cover-sub">${esc(s.subtitle)}</p>
          <div class="meta-row">${s.meta.map(m => `<span class="meta-pill">${esc(m)}</span>`).join('')}</div>
        </div>
        <div class="hero-mic"><img src="assets/hero_mic.png" alt="Podcast Microphone" /></div>
      </div>`;
  } else if (s.layout === 'three_cards') {
    inner = headerHtml(s) + `<div class="cards-3">${s.cards.map((c,k) => `
      <div class="card">
        <span class="badge-pill ${k===1?'bg-black':'bg-pink'}">${esc(c.badge)}</span>
        <h3>${esc(c.heading)}</h3>
        <p>${esc(c.body)}</p>
        <div class="card-bar ${k===1?'bg-black':'bg-pink'}"></div>
      </div>`).join('')}</div>`;
  } else if (s.layout === 'comparison') {
    inner = headerHtml(s) + `
      <div class="comp-wrap">
        <div class="comp-cols">
          <div class="card">
            <span class="badge-pill bg-pink">${esc(s.left.tag)}</span>
            <h3>${esc(s.left.heading)}</h3>
            <ul class="comp-list">${s.left.points.map(p => `<li><span class="dot bg-pink"></span><span>${esc(p)}</span></li>`).join('')}</ul>
          </div>
          <div class="card">
            <span class="badge-pill bg-black">${esc(s.right.tag)}</span>
            <h3>${esc(s.right.heading)}</h3>
            <ul class="comp-list">${s.right.points.map(p => `<li><span class="dot bg-black"></span><span>${esc(p)}</span></li>`).join('')}</ul>
          </div>
        </div>
        <div class="footer-bar"><span class="dot bg-pink" style="margin-top:0"></span><span>${esc(s.footerNote)}</span></div>
      </div>`;
  } else if (s.layout === 'steps_4') {
    inner = headerHtml(s) + `<div class="grid-2x2">${s.items.map((it,k) => `
      <div class="step-card">
        <div class="step-circle ${(k===1||k===2)?'bg-black':'bg-pink'}">${esc(it.num)}</div>
        <div><h3 style="font-size:18px;margin-bottom:6px">${esc(it.heading)}</h3><p style="font-size:13.5px;color:#423F44;line-height:1.48">${esc(it.body)}</p></div>
      </div>`).join('')}</div>`;
  } else if (s.layout === 'timeline') {
    inner = headerHtml(s) + `<div class="timeline-4">${s.stages.map((st,k) => `
      <div class="t-card">
        <span class="badge-pill ${k%2===0?'bg-pink':'bg-black'}" style="margin-bottom:8px">${esc(st.time)}</span>
        <div class="t-num">0${k+1}</div>
        <h3 style="font-size:16.5px;margin-bottom:8px">${esc(st.heading)}</h3>
        <p style="font-size:13px;color:#423F44;line-height:1.48">${esc(st.body)}</p>
      </div>`).join('')}</div>`;
  } else if (s.layout === 'two_col_checklist') {
    inner = headerHtml(s) + `<div class="comp-cols">
      <div class="card">
        <div class="check-strip bg-pink">${esc(s.leftTitle)}</div>
        ${s.leftItems.map(it => `<div class="check-item"><span class="chk-ico">✓</span><span>${esc(it)}</span></div>`).join('')}
      </div>
      <div class="card">
        <div class="check-strip bg-black">${esc(s.rightTitle)}</div>
        ${s.rightItems.map(it => `<div class="check-item"><span class="chk-ico">✓</span><span>${esc(it)}</span></div>`).join('')}
      </div>
    </div>`;
  } else if (s.layout === 'highlight_grid') {
    inner = headerHtml(s) + `<div class="grid-2x2">${s.items.map((it,k) => `
      <div class="hl-card">
        <div class="hl-bar ${(k===1||k===2)?'bg-black':'bg-pink'}"></div>
        <div><h3 style="font-size:18px;margin-bottom:8px">${esc(it.heading)}</h3><p style="font-size:13.5px;color:#423F44;line-height:1.5">${esc(it.body)}</p></div>
      </div>`).join('')}</div>`;
  } else if (s.layout === 'closing') {
    inner = `
      <div class="closing-grid">
        <div>
          <img src="assets/brand_mark.png" alt="Logo" style="height:68px;margin-bottom:18px" />
          <div class="cover-title">${esc(s.title)}</div>
          <p class="cover-sub">${esc(s.subtitle)}</p>
          <div class="footer-bar" style="justify-content:center;font-weight:700">${esc(s.cta)}</div>
        </div>
        <div class="closing-box">
          <img class="closing-mini-mic" src="assets/hero_mic.png" alt="Mic" />
          <span class="badge-pill bg-pink">LAUNCH CHECKLIST</span>
          ${s.checklist.map(c => `<div class="chk-row">${esc(c)}</div>`).join('')}
        </div>
      </div>`;
  }

  return `<div class="slide-frame ${isCoverStyle ? 'bg-cover' : 'bg-content'}">${inner}</div>`;
}

function renderSlide(i) {
  idx = i;
  const s = SLIDES[i];
  document.getElementById('slideRoot').innerHTML = buildSlideMarkup(s);
  document.getElementById('scriptNum').textContent = s.number;
  document.getElementById('scriptText').textContent = s.script;

  document.querySelectorAll('.dot-btn').forEach((b, bi) => b.classList.toggle('active', bi === i));
}

function nextSlide() { renderSlide((idx + 1) % SLIDES.length); }
function prevSlide() { renderSlide((idx - 1 + SLIDES.length) % SLIDES.length); }
function toggleScript() {
  const w = document.getElementById('stageWrap');
  w.classList.toggle('with-script');
  document.getElementById('btnScript').classList.toggle('active');
}

document.addEventListener('keydown', e => {
  if (e.key === 'ArrowRight' || e.key === ' ') nextSlide();
  if (e.key === 'ArrowLeft') prevSlide();
});

const nav = document.getElementById('dotsNav');
SLIDES.forEach((_, i) => {
  const b = document.createElement('button');
  b.className = 'dot-btn';
  b.title = 'Slide ' + (i + 1);
  b.onclick = () => renderSlide(i);
  nav.appendChild(b);
});
renderSlide(0);
document.getElementById('printDeck').innerHTML = SLIDES.map(buildSlideMarkup).join('');
</script>
</body>
</html>
'@
$html = $htmlTemplate.Replace('__SLIDES_JSON__', $slidesJson)
$htmlOut = Join-Path $root "presentation.html"
Write-Utf8 $htmlOut $html
Write-Output "Generated HTML: $htmlOut"
