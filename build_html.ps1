Add-Type -AssemblyName System.IO.Compression.FileSystem
$ErrorActionPreference = 'Stop'
$source = 'C:\Users\ngon4\Downloads\Оценка движений в художественной гимнастике методами компьютерного зрения.pptx'
$output = Join-Path (Get-Location) 'Презентация_гимнастика.html'
$culture = [System.Globalization.CultureInfo]::InvariantCulture
$slideW = 12192000.0
$slideH = 6858000.0
$zip = [System.IO.Compression.ZipFile]::OpenRead($source)

function Read-XmlEntry($entry) {
  $reader = [IO.StreamReader]::new($entry.Open())
  try { [xml]$doc = $reader.ReadToEnd(); return $doc } finally { $reader.Dispose() }
}
function Get-EntryXml([string]$path) {
  $entry = $zip.GetEntry($path)
  if (!$entry) { return $null }
  return Read-XmlEntry $entry
}
function Html([string]$s) { return [System.Net.WebUtility]::HtmlEncode($s) }
function Get-Color($node, [string]$fallback = '') {
  if (!$node) { return $fallback }
  $colorNode = $node.SelectSingleNode(".//*[local-name()='srgbClr' or local-name()='schemeClr' or local-name()='sysClr']")
  if (!$colorNode) { return $fallback }
  if ($colorNode.LocalName -eq 'srgbClr') { return ('#' + $colorNode.GetAttribute('val')) }
  if ($colorNode.LocalName -eq 'sysClr') {
    $last = $colorNode.GetAttribute('lastClr'); if ($last) { return ('#' + $last) }
  }
  $key = $colorNode.GetAttribute('val')
  if ($scheme.ContainsKey($key)) { return $scheme[$key] }
  return $fallback
}
function Emu([string]$v, [double]$fallback) {
  $n = 0.0
  if ([double]::TryParse($v, [System.Globalization.NumberStyles]::Float, $culture, [ref]$n)) { return $n / 914400.0 }
  return $fallback
}
function Pct([double]$value, [double]$total) {
  return (($value / $total * 100).ToString('0.####', $culture) + '%')
}
function Run-Css($run, $paragraph) {
  $rp = $run.SelectSingleNode("./*[local-name()='rPr' or local-name()='defRPr']")
  if (!$rp -and $paragraph) { $rp = $paragraph.SelectSingleNode("./*[local-name()='pPr']/*[local-name()='defRPr']") }
  $css = [System.Collections.Generic.List[string]]::new()
  if ($rp) {
    $sz = $rp.GetAttribute('sz')
    if ($sz) {
      $pt = 0.0
      if ([double]::TryParse($sz, [System.Globalization.NumberStyles]::Float, $culture, [ref]$pt)) {
        $css.Add('font-size:' + (($pt / 100.0 * 96.0 / 72.0).ToString('0.##', $culture)) + 'px')
      }
    }
    if ($rp.GetAttribute('b') -eq '1') { $css.Add('font-weight:700') }
    if ($rp.GetAttribute('i') -eq '1') { $css.Add('font-style:italic') }
    if ($rp.GetAttribute('u') -and $rp.GetAttribute('u') -ne 'none') { $css.Add('text-decoration:underline') }
    $font = $rp.SelectSingleNode("./*[local-name()='latin']")
    if ($font -and $font.GetAttribute('typeface')) { $css.Add('font-family:' + (Html($font.GetAttribute('typeface'))) + ',Manrope,sans-serif') }
    $color = Get-Color $rp '#1B2333'
    if ($color) { $css.Add('color:' + $color) }
  }
  return ($css -join ';')
}
function Text-Body($txBody) {
  if (!$txBody) { return '' }
  $bodyPr = $txBody.SelectSingleNode("./*[local-name()='bodyPr']")
  $padL = 0.08; $padR = 0.08; $padT = 0.04; $padB = 0.04
  if ($bodyPr) {
    $padL = Emu $bodyPr.GetAttribute('lIns') $padL
    $padR = Emu $bodyPr.GetAttribute('rIns') $padR
    $padT = Emu $bodyPr.GetAttribute('tIns') $padT
    $padB = Emu $bodyPr.GetAttribute('bIns') $padB
  }
  $anchor = if ($bodyPr) { $bodyPr.GetAttribute('anchor') } else { '' }
  $valign = switch ($anchor) { 'ctr' {'center'} 'b' {'flex-end'} default {'flex-start'} }
  $sb = [Text.StringBuilder]::new()
  [void]$sb.Append('<div class="text-body" style="padding:' + ($padT*96).ToString('0.##',$culture) + 'px ' + ($padR*96).ToString('0.##',$culture) + 'px ' + ($padB*96).ToString('0.##',$culture) + 'px ' + ($padL*96).ToString('0.##',$culture) + 'px;justify-content:' + $valign + '">')
  foreach ($p in $txBody.SelectNodes("./*[local-name()='p']")) {
    $pPr = $p.SelectSingleNode("./*[local-name()='pPr']")
    $align = if ($pPr) { $pPr.GetAttribute('algn') } else { '' }
    $alignCss = switch ($align) { 'ctr' {'center'} 'r' {'right'} 'just' {'justify'} default {'left'} }
    $bullet = if ($pPr) { $pPr.SelectSingleNode("./*[local-name()='buChar' or local-name()='buAutoNum']") } else { $null }
    $line = ''
    if ($bullet) { $bulletChar = $bullet.GetAttribute('char'); if (!$bulletChar) { $bulletChar = '•' }; $line += '<span class="bullet">' + (Html $bulletChar) + ' </span>' }
    foreach ($c in $p.ChildNodes) {
      if ($c.LocalName -in @('r','fld')) {
        $t = $c.SelectSingleNode("./*[local-name()='t']")
        if ($t -and $t.InnerText -eq '‹#›') {
          $line += '<span class="slide-number-field" contenteditable="false" data-slide-number style="' + (Run-Css $c $p) + '">1</span>'
        } elseif ($t) { $line += '<span style="' + (Run-Css $c $p) + '">' + (Html $t.InnerText) + '</span>' }
      } elseif ($c.LocalName -eq 'br') { $line += '<br>' }
      elseif ($c.LocalName -eq 't') { $line += '<span>' + (Html $c.InnerText) + '</span>' }
    }
    if ($line -eq '') { $line = '&#8203;' }
    [void]$sb.Append('<div class="para" style="text-align:' + $alignCss + '">' + $line + '</div>')
  }
  [void]$sb.Append('</div>')
  return $sb.ToString()
}
function Fill-Css($shapePr) {
  $fillNode = $shapePr.SelectSingleNode("./*[local-name()='solidFill']")
  if (!$fillNode) { return '' }
  $color = Get-Color $fillNode ''
  if ($color) { return 'background-color:' + $color + ';' }
  return ''
}
function Line-Css($shapePr) {
  $ln = $shapePr.SelectSingleNode("./*[local-name()='ln']")
  if (!$ln -or $ln.SelectSingleNode("./*[local-name()='noFill']")) { return '' }
  $color = Get-Color $ln '#1B2333'
  $w = 1.0; $n = 0.0
  if ([double]::TryParse($ln.GetAttribute('w'), [System.Globalization.NumberStyles]::Float, $culture, [ref]$n)) { $w = [Math]::Max(0.5, $n / 12700.0 * 96.0 / 72.0) }
  return 'border:' + $w.ToString('0.##',$culture) + 'px solid ' + $color + ';'
}
function Get-Transform($el) {
  $xf = $el.SelectSingleNode("./*[local-name()='spPr']/*[local-name()='xfrm']")
  if (!$xf) { $xf = $el.SelectSingleNode("./*[local-name()='xfrm']") }
  if (!$xf) { return $null }
  $off = $xf.SelectSingleNode("./*[local-name()='off']"); $ext = $xf.SelectSingleNode("./*[local-name()='ext']")
  if (!$off -or !$ext) { return $null }
  return @{ X=(Emu $off.GetAttribute('x') 0); Y=(Emu $off.GetAttribute('y') 0); W=(Emu $ext.GetAttribute('cx') 0); H=(Emu $ext.GetAttribute('cy') 0); Rot=$xf.GetAttribute('rot'); FlipH=$xf.GetAttribute('flipH') }
}
function Box-Style($tr) {
  $s = 'left:' + (Pct ($tr.X*914400) $slideW) + ';top:' + (Pct ($tr.Y*914400) $slideH) + ';width:' + (Pct ($tr.W*914400) $slideW) + ';height:' + (Pct ($tr.H*914400) $slideH) + ';'
  if ($tr.Rot) {
    $rot = 0.0
    if ([double]::TryParse($tr.Rot,[System.Globalization.NumberStyles]::Float,$culture,[ref]$rot)) { $s += 'transform:rotate(' + ($rot/60000).ToString('0.##',$culture) + 'deg);' }
  }
  return $s
}
function Table-Body($frame) {
  $tbl = $frame.SelectSingleNode(".//*[local-name()='tbl']")
  if (!$tbl) { return '' }
  $cols = @($tbl.SelectNodes("./*[local-name()='tblGrid']/*[local-name()='gridCol']"))
  $widths = @($cols | ForEach-Object { Emu $_.GetAttribute('w') 1 })
  $sum = ($widths | Measure-Object -Sum).Sum
  $s = '<table class="source-table"><colgroup>'
  foreach ($w in $widths) { $s += '<col style="width:' + (($w/$sum*100).ToString('0.##',$culture)) + '%">' }
  $s += '</colgroup><tbody>'
  foreach ($row in $tbl.SelectNodes("./*[local-name()='tr']")) {
    $s += '<tr>'
    foreach ($cell in $row.SelectNodes("./*[local-name()='tc']")) {
      $tcPr = $cell.SelectSingleNode("./*[local-name()='tcPr']")
      $fill = Get-Color $tcPr ''
      $style = if ($fill) { 'background-color:' + $fill + ';' } else { '' }
      $s += '<td contenteditable="false" style="' + $style + '">' + (Text-Body $cell.SelectSingleNode("./*[local-name()='txBody']")) + '</td>'
    }
    $s += '</tr>'
  }
  return ($s + '</tbody></table>')
}

try {
  $scheme = @{}
  $theme = Get-EntryXml 'ppt/theme/theme1.xml'
  if ($theme) {
    foreach ($c in $theme.SelectNodes("//*[local-name()='clrScheme']/*")) {
      $col = Get-Color $c ''
      if ($col) { $scheme[$c.LocalName] = $col }
    }
  }
  $presentation = Get-EntryXml 'ppt/presentation.xml'
  $size = $presentation.SelectSingleNode("//*[local-name()='sldSz']")
  if ($size) { $slideW = [double]::Parse($size.GetAttribute('cx'),$culture); $slideH = [double]::Parse($size.GetAttribute('cy'),$culture) }
  $masterBg = '#F6F4EF'
  $master = Get-EntryXml 'ppt/slideMasters/slideMaster1.xml'
  if ($master) { $bg = $master.SelectSingleNode("//*[local-name()='bg']"); $color = Get-Color $bg ''; if ($color) { $masterBg = $color } }

  $relsEntry = $zip.GetEntry('ppt/_rels/presentation.xml.rels')
  $relsDoc = Read-XmlEntry $relsEntry
  $presentationRels = @{}
  foreach ($rel in $relsDoc.SelectNodes("//*[local-name()='Relationship']")) { $presentationRels[$rel.GetAttribute('Id')] = $rel.GetAttribute('Target') }
  $slides = [System.Collections.Generic.List[string]]::new()
  $slideTitles = [System.Collections.Generic.List[string]]::new()
  $slideIdNodes = $presentation.SelectNodes("//*[local-name()='sldId']")
  $index = 0
  foreach ($sid in $slideIdNodes) {
    $index++
    $rid = $sid.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $target = $presentationRels[$rid]
    if (!$target) { continue }
    $slidePath = 'ppt/' + $target.Replace('../','')
    $slideXml = Get-EntryXml $slidePath
    if (!$slideXml) { continue }
    $slideFileName = [IO.Path]::GetFileName($slidePath)
    $slideRelPath = 'ppt/slides/_rels/' + $slideFileName + '.rels'
    $slideRelDoc = Get-EntryXml $slideRelPath
    $slideRels = @{}
    if ($slideRelDoc) { foreach ($rel in $slideRelDoc.SelectNodes("//*[local-name()='Relationship']")) { $slideRels[$rel.GetAttribute('Id')] = $rel.GetAttribute('Target') } }
    $slideBg = $masterBg
    $bgNode = $slideXml.SelectSingleNode("//*[local-name()='cSld']/*[local-name()='bg']")
    if ($bgNode) { $bc = Get-Color $bgNode ''; if ($bc) { $slideBg = $bc } }
    $sb = [Text.StringBuilder]::new()
    [void]$sb.Append('<article class="slide" data-slide="' + ($index-1) + '" style="--slide-bg:' + $slideBg + '">')
    $titleCandidates = [System.Collections.Generic.List[object]]::new()
    $fallbackTitle = $null
    $tree = $slideXml.SelectSingleNode("//*[local-name()='spTree']")
    foreach ($el in $tree.ChildNodes) {
      if ($el.LocalName -in @('nvGrpSpPr','grpSpPr')) { continue }
      $tr = Get-Transform $el
      if (!$tr) { continue }
      $boxStyle = Box-Style $tr
      $nameNode = $el.SelectSingleNode(".//*[local-name()='cNvPr']")
      $shapeName = if ($nameNode) { Html($nameNode.GetAttribute('name')) } else { '' }
      if ($el.LocalName -eq 'pic') {
        $blip = $el.SelectSingleNode(".//*[local-name()='blip']")
        $imgRel = if ($blip) { $blip.GetAttribute('embed','http://schemas.openxmlformats.org/officeDocument/2006/relationships') } else { '' }
        $targetMedia = $slideRels[$imgRel]
        if ($targetMedia) {
          $mediaPath = 'ppt/' + $targetMedia.Replace('../','')
          $imgEntry = $zip.GetEntry($mediaPath)
          if ($imgEntry) {
            $memory = [IO.MemoryStream]::new(); $stream = $imgEntry.Open(); try { $stream.CopyTo($memory); $bytes = $memory.ToArray() } finally { $stream.Dispose(); $memory.Dispose() }
            $ext = [IO.Path]::GetExtension($mediaPath).ToLowerInvariant()
            $mime = if ($ext -eq '.jpg' -or $ext -eq '.jpeg') { 'image/jpeg' } elseif ($ext -eq '.gif') { 'image/gif' } else { 'image/png' }
            $uri = 'data:' + $mime + ';base64,' + [Convert]::ToBase64String($bytes)
            $srcRect = $el.SelectSingleNode(".//*[local-name()='srcRect']")
            $imageStyle = 'width:100%;height:100%;object-fit:fill;'
            if ($srcRect) {
              $l=[double]$srcRect.GetAttribute('l')/100000; $r=[double]$srcRect.GetAttribute('r')/100000; $t=[double]$srcRect.GetAttribute('t')/100000; $b=[double]$srcRect.GetAttribute('b')/100000
              $cw=[Math]::Max(0.01,1-$l-$r); $ch=[Math]::Max(0.01,1-$t-$b)
              $imageStyle='position:absolute;width:'+(100/$cw).ToString('0.##',$culture)+'%;height:'+(100/$ch).ToString('0.##',$culture)+'%;left:'+(-100*$l/$cw).ToString('0.##',$culture)+'%;top:'+(-100*$t/$ch).ToString('0.##',$culture)+'%;object-fit:fill;'
            }
            $flip = if ($tr.FlipH -eq '1') { ' transform:scaleX(-1);' } else { '' }
            [void]$sb.Append('<div class="object picture" data-name="' + $shapeName + '" style="' + $boxStyle + 'overflow:hidden"><img alt="" src="' + $uri + '" style="' + $imageStyle + $flip + '"></div>')
          }
        }
      } elseif ($el.LocalName -eq 'graphicFrame') {
        $table = Table-Body $el
        if ($table) { [void]$sb.Append('<div class="object table-object" data-name="' + $shapeName + '" style="' + $boxStyle + '">' + $table + '</div>') }
      } elseif ($el.LocalName -in @('sp','cxnSp')) {
        $spPr = $el.SelectSingleNode("./*[local-name()='spPr']")
        $fill = Fill-Css $spPr
        $line = Line-Css $spPr
        $geom = $spPr.SelectSingleNode("./*[local-name()='prstGeom']")
        $radius = ''
        if ($geom -and $geom.GetAttribute('prst') -eq 'ellipse') { $radius='border-radius:50%;' }
        elseif ($geom -and $geom.GetAttribute('prst') -eq 'roundRect') { $radius='border-radius:12px;' }
        $txBody = $el.SelectSingleNode("./*[local-name()='txBody']")
        if ($txBody -and $el.LocalName -eq 'cxnSp' -and !(@($txBody.SelectNodes(".//*[local-name()='t']") | ForEach-Object {$_.InnerText} | Where-Object {$_.Trim().Length -gt 0}).Count)) { $txBody = $null }
        if ($txBody) {
          $text = Text-Body $txBody
          $txText = (@($txBody.SelectNodes(".//*[local-name()='t']") | ForEach-Object {$_.InnerText}) -join '')
          if ($txText.Trim().Length -gt 0 -and !$txText.Contains('‹#›') -and !$fallbackTitle) {
            $fallbackTitle = @{Text=$txText.Trim();Name=$shapeName}
          }
          if ($tr.Y -lt 3.3 -and $tr.H -lt 1.5 -and $tr.W -gt 1.0 -and $txText.Trim().Length -gt 2 -and !$txText.Contains('‹#›')) {
            $titleCandidates.Add(@{Y=$tr.Y;Text=$txText.Trim();Name=$shapeName})
          }
          [void]$sb.Append('<div class="object text-object editable-text" contenteditable="false" spellcheck="false" data-name="' + $shapeName + '" style="' + $boxStyle + $fill + $line + $radius + '">' + $text + '</div>')
        } elseif ($el.LocalName -eq 'cxnSp') {
          $ln=$spPr.SelectSingleNode("./*[local-name()='ln']"); $col=Get-Color $ln '#1B2333'; $thick=2.0
          if ($ln -and $ln.GetAttribute('w')) { $tmp=0.0; if([double]::TryParse($ln.GetAttribute('w'),[System.Globalization.NumberStyles]::Float,$culture,[ref]$tmp)){$thick=[Math]::Max(1,$tmp/12700*96/72)} }
          if ($tr.W -le 0.01) {
            [void]$sb.Append('<div class="object line-object" data-name="' + $shapeName + '" style="' + $boxStyle + 'border-left:' + $thick.ToString('0.##',$culture) + 'px solid ' + $col + ';"></div>')
          } elseif ($tr.H -le 0.01) {
            [void]$sb.Append('<div class="object line-object" data-name="' + $shapeName + '" style="' + $boxStyle + 'border-top:' + $thick.ToString('0.##',$culture) + 'px solid ' + $col + ';"></div>')
          } else {
            [void]$sb.Append('<svg class="object line-object" data-name="' + $shapeName + '" style="' + $boxStyle + 'overflow:visible" viewBox="0 0 100 100" preserveAspectRatio="none"><line x1="0" y1="0" x2="100" y2="100" stroke="' + $col + '" stroke-width="' + $thick.ToString('0.##',$culture) + '" vector-effect="non-scaling-stroke"/></svg>')
          }
        } else {
          [void]$sb.Append('<div class="object shape-object" data-name="' + $shapeName + '" style="' + $boxStyle + $fill + $line + $radius + '"></div>')
        }
      }
    }
    $candidate = $titleCandidates | Sort-Object Y | Select-Object -First 1
    $titleNode = if ($candidate) { $candidate } else { $fallbackTitle }
    $label = if ($titleNode) { $titleNode.Text } else { 'Слайд ' + $index }
    if ($label.Length -gt 58) { $label = $label.Substring(0,55) + '…' }
    [void]$sb.Append('</article>')
    $markup = $sb.ToString()
    $markup = $markup.Replace('<article class="slide" data-slide="' + ($index-1) + '" style="', '<article class="slide" data-slide="' + ($index-1) + '" data-title="' + (Html $label) + '" style="')
    if ($titleNode -and $titleNode.Name) {
      $oldName = 'data-name="' + $titleNode.Name + '"'
      $markup = $markup.Replace($oldName, $oldName + ' data-sidebar-title="true"')
    }
    $slides.Add($markup)
    $slideTitles.Add($label)
  }

  $nav = [Text.StringBuilder]::new()
  for ($i=0; $i -lt $slideTitles.Count; $i++) {
    $active = if ($i -eq 0) { ' active' } else { '' }
    [void]$nav.Append('<button class="slide-link' + $active + '" type="button" data-go="' + $i + '"><span class="slide-number">' + ($i+1).ToString('00') + '</span><span class="slide-label">' + (Html $slideTitles[$i]) + '</span></button>')
  }
  $deck = $slides -join "`n"
  $html = @'
<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light">
<title>Автоматизация судейства — HTML-презентация</title>
<style>
@import url('https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700;800&display=swap');
:root{--ink:#1b2333;--muted:#667085;--line:#deddd8;--paper:#f6f4ef;--blue:#2f6db5;--orange:#d9822b;--panel:#fff;--soft:#f2f4f7;font-family:Manrope,Arial,sans-serif;color:var(--ink)}*{box-sizing:border-box}body{margin:0;background:#eef0f3;color:var(--ink);font-family:Manrope,Arial,sans-serif}.app{min-height:100vh;display:flex;flex-direction:column}.topbar{height:66px;flex:0 0 auto;background:white;border-bottom:1px solid var(--line);display:flex;align-items:center;gap:16px;padding:0 24px}.brand-mark{width:36px;height:36px;border-radius:11px;background:var(--ink);color:white;display:grid;place-items:center;font-size:18px;font-weight:800}.brand-title{font-weight:750;font-size:16px;line-height:1.15}.brand-subtitle{font-size:12px;color:var(--muted);margin-top:3px}.spacer{flex:1}.top-actions{display:flex;gap:8px;align-items:center}.button{appearance:none;border:1px solid #d5d8de;background:#fff;color:var(--ink);border-radius:9px;padding:9px 13px;font:600 13px Manrope,Arial,sans-serif;cursor:pointer;transition:.15s ease;white-space:nowrap}.button:hover{border-color:#9aa3b2;background:#f8fafc}.button.primary{background:var(--ink);border-color:var(--ink);color:white}.button.primary:hover{background:#2a3549}.button.accent{background:var(--blue);border-color:var(--blue);color:#fff}.button.danger{color:#a23429}.button:disabled{opacity:.45;cursor:not-allowed}.workspace{display:grid;grid-template-columns:260px minmax(0,1fr);gap:22px;padding:22px;max-width:1800px;width:100%;margin:0 auto;flex:1}.sidebar{background:white;border:1px solid var(--line);border-radius:14px;overflow:hidden;display:flex;flex-direction:column;min-height:480px;max-height:calc(100vh - 110px)}.sidebar-head{padding:17px 16px 12px;border-bottom:1px solid #ecebe7}.sidebar-head strong{font-size:13px}.sidebar-head div{font-size:11px;color:var(--muted);margin-top:4px}.slide-list{padding:8px;overflow:auto;flex:1}.slide-link{width:100%;display:flex;align-items:center;text-align:left;gap:10px;padding:9px;border:1px solid transparent;border-radius:9px;background:transparent;color:var(--ink);cursor:pointer;font:500 12px Manrope,Arial,sans-serif;margin-bottom:3px}.slide-link:hover{background:#f6f7f8}.slide-link.active{background:#eef4fc;border-color:#cbdcf4}.slide-number{width:30px;height:26px;flex:0 0 30px;border-radius:7px;background:#f1f2f4;color:#687083;display:grid;place-items:center;font-size:11px;font-weight:700}.slide-link.active .slide-number{background:var(--blue);color:white}.slide-label{line-height:1.25}.sidebar-foot{border-top:1px solid #ecebe7;padding:11px 14px;display:flex;gap:8px}.sidebar-foot .button{flex:1}.main{min-width:0;display:flex;flex-direction:column;gap:14px}.toolbar{background:white;border:1px solid var(--line);border-radius:12px;min-height:54px;padding:8px 10px;display:flex;align-items:center;gap:8px;flex-wrap:wrap}.toolbar .divider{height:25px;width:1px;background:#e1e3e7;margin:0 3px}.slide-count{font-size:12px;color:var(--muted);padding:0 6px;white-space:nowrap}.help-card{background:#fff9ef;border:1px solid #f2d9b7;color:#583f27;padding:12px 15px;border-radius:10px;font-size:13px;line-height:1.5;display:flex;gap:10px;align-items:flex-start}.help-card strong{color:#382818}.help-card button{margin-left:auto;background:transparent;border:0;color:#725a41;cursor:pointer;font-size:18px;line-height:1}.stage-wrap{background:#dfe2e6;border:1px solid #d0d3d8;border-radius:13px;padding:14px;display:grid;place-items:center;flex:1;min-height:0;overflow:hidden}.stage{position:relative;width:min(100%,1320px);aspect-ratio:16/9;box-shadow:0 12px 40px #17203322;border-radius:3px;overflow:hidden;background:var(--paper)}.slide{position:absolute;inset:0;width:100%;height:100%;overflow:hidden;background:var(--slide-bg,#f6f4ef);display:none}.slide.active{display:block}.object{position:absolute;box-sizing:border-box}.text-object{display:flex;overflow:visible;color:var(--ink);font-family:Manrope,Arial,sans-serif;white-space:pre-wrap;overflow-wrap:anywhere;line-height:1.18}.text-body{width:100%;height:100%;display:flex;flex-direction:column;overflow:visible}.para{min-height:1em;white-space:pre-wrap}.bullet{color:inherit}.picture img{display:block;max-width:none}.source-table{border-collapse:collapse;width:100%;height:100%;table-layout:fixed;font-family:Manrope,Arial,sans-serif;color:var(--ink);font-size:11px;line-height:1.08}.source-table td{border:1px solid #a9adb4;padding:3px 4px;vertical-align:middle;overflow:hidden;overflow-wrap:anywhere}.source-table .text-body{padding:0!important;justify-content:center}.source-table .para{min-height:0}.edit-mode .editable-text{outline:1px dashed #2f6db588;outline-offset:1px;cursor:text}.edit-mode .editable-text:focus{outline:2px solid var(--blue);background:#ffffff18}.edit-mode .picture{cursor:pointer}.edit-mode .picture.selected{outline:3px solid var(--orange);outline-offset:2px}.edit-mode .table-object td{outline:1px dashed #2f6db544}.stage-note{font-size:11px;color:#596273;padding:0 3px}.hidden{display:none!important}.footer-hint{font-size:11px;color:#687083;text-align:center;padding:0 0 6px}.button-label{display:inline}.slide:focus{outline:0}@media(max-width:1000px){.workspace{grid-template-columns:220px minmax(0,1fr);gap:14px;padding:14px}.topbar{padding:0 15px}.toolbar .button{padding:8px 10px}.brand-subtitle{display:none}}@media(max-width:760px){.topbar{height:auto;min-height:62px;flex-wrap:wrap;padding:10px 13px}.top-actions .optional{display:none}.workspace{display:flex;flex-direction:column;padding:10px}.sidebar{max-height:220px;min-height:160px}.slide-list{display:flex;gap:4px;overflow:auto}.slide-link{width:190px;min-width:190px;height:55px}.sidebar-foot{display:none}.stage-wrap{padding:6px;min-height:220px}.toolbar{gap:6px}.toolbar .button{font-size:12px}.slide-count{margin-left:auto}}
@media print{body{background:white}.topbar,.sidebar,.toolbar,.help-card,.footer-hint,.stage-note{display:none!important}.workspace{display:block;padding:0}.stage-wrap{display:block;background:white;padding:0;border:0;overflow:visible}.stage{width:100%;height:auto;aspect-ratio:auto;box-shadow:none;border-radius:0}.slide{position:relative!important;display:block!important;width:100%;height:auto;aspect-ratio:16/9;page-break-after:always;break-after:page}}
</style>
</head>
<body>
<div class="app" id="app">
 <header class="topbar">
  <div class="brand-mark">Г</div>
  <div><div class="brand-title">Автоматизация судейства</div><div class="brand-subtitle">Интерактивная HTML-презентация · 21 слайд</div></div>
  <div class="spacer"></div>
  <div class="top-actions"><button class="button optional" id="helpToggle" type="button">Как редактировать</button><button class="button primary" id="download" type="button">Скачать HTML</button></div>
 </header>
 <div class="workspace">
  <aside class="sidebar">
   <div class="sidebar-head"><strong>Слайды</strong><div>Выберите нужный слайд</div></div>
   <nav class="slide-list" id="slideList">@@NAV@@</nav>
   <div class="sidebar-foot"><button class="button" id="addSlide" type="button">＋ Новый</button><button class="button danger" id="deleteSlide" type="button">Удалить</button></div>
  </aside>
  <main class="main">
   <section class="toolbar" aria-label="Инструменты">
    <button class="button" id="prev" type="button" title="Стрелка влево">← Назад</button><button class="button" id="next" type="button" title="Стрелка вправо">Далее →</button>
    <span class="slide-count" id="slideCount"></span><span class="divider"></span>
    <button class="button" id="editToggle" type="button">✎ Редактировать</button><button class="button hidden" id="addText" type="button">＋ Текстовый блок</button><button class="button hidden" id="addImage" type="button">＋ Изображение</button>
    <button class="button hidden" id="moveUp" type="button" title="Переместить слайд выше">↑ Вверх</button><button class="button hidden" id="moveDown" type="button" title="Переместить слайд ниже">↓ Вниз</button>
    <input id="imageFile" type="file" accept="image/*" class="hidden">
    <span class="spacer"></span><button class="button optional" id="present" type="button">▶ Показ</button>
   </section>
   <section class="help-card" id="helpCard"><span>💡</span><div><strong>Начните с выбора слайда.</strong> Нажмите «Редактировать», затем щёлкните по тексту и внесите правки. Переставляйте слайды кнопками «Вверх» и «Вниз» или перетаскивайте их в списке слева. Изменения сохраняются в этом браузере автоматически; «Скачать HTML» создаёт копию с правками.</div><button type="button" id="dismissHelp" aria-label="Скрыть">×</button></section>
   <div class="stage-wrap"><div class="stage" id="stage">@@DECK@@</div></div>
   <div class="stage-note" id="stageNote">Текст на слайдах редактируется; исходные пометки автора сохранены.</div>
   <div class="footer-hint">Клавиши ← и → переключают слайды. Для показа нажмите «Показ» или F.</div>
  </main>
 </div>
</div>
<script>
(()=>{
const app=document.getElementById('app'),stage=document.getElementById('stage'),list=document.getElementById('slideList');
let slides=Array.from(stage.querySelectorAll('.slide')),links=Array.from(list.querySelectorAll('.slide-link')),active=0,editing=false,selectedImage=null;
const key='gymnastics-html-editor-v2';
const els={count:document.getElementById('slideCount'),prev:document.getElementById('prev'),next:document.getElementById('next'),edit:document.getElementById('editToggle'),addText:document.getElementById('addText'),addImage:document.getElementById('addImage'),file:document.getElementById('imageFile'),addSlide:document.getElementById('addSlide'),del:document.getElementById('deleteSlide'),up:document.getElementById('moveUp'),down:document.getElementById('moveDown'),download:document.getElementById('download'),present:document.getElementById('present'),help:document.getElementById('helpCard')};
function current(){return slides[active]}
function refreshList(){list.innerHTML='';slides.forEach((s,i)=>{let title=s.querySelector('[data-sidebar-title]')?.innerText?.trim().replace(/\s+/g,' ')||s.dataset.title||s.querySelector('.editable-text')?.innerText?.trim().replace(/\s+/g,' ')||('Слайд '+(i+1));if(title.length>58)title=title.slice(0,55)+'…';let b=document.createElement('button');b.type='button';b.className='slide-link'+(i===active?' active':'');b.dataset.go=i;b.draggable=editing;let n=document.createElement('span');n.className='slide-number';n.textContent=String(i+1).padStart(2,'0');let t=document.createElement('span');t.className='slide-label';t.textContent=title;b.append(n,t);list.appendChild(b)});links=Array.from(list.querySelectorAll('.slide-link'));els.count.textContent=(active+1)+' / '+slides.length;els.prev.disabled=active===0;els.next.disabled=active===slides.length-1;els.up.disabled=active===0;els.down.disabled=active===slides.length-1;}
function renumber(){slides.forEach((s,i)=>s.querySelectorAll('[data-slide-number]').forEach(n=>n.textContent=String(i+1)))}
function setActive(i){active=Math.max(0,Math.min(slides.length-1,i));slides.forEach((s,n)=>s.classList.toggle('active',n===active));renumber();refreshList();selectedImage=null;save();}
function save(){try{localStorage.setItem(key,JSON.stringify({slides:slides.map(s=>s.outerHTML)}))}catch(e){}}
function restore(){try{let data=JSON.parse(localStorage.getItem(key)||'null');if(data?.slides?.length){stage.innerHTML=data.slides.join('');slides=Array.from(stage.querySelectorAll('.slide'))}}catch(e){}}
function setEditing(on){editing=on;app.classList.toggle('edit-mode',editing);els.edit.textContent=editing?'✓ Готово':'✎ Редактировать';els.addText.classList.toggle('hidden',!editing);els.addImage.classList.toggle('hidden',!editing);els.up.classList.toggle('hidden',!editing);els.down.classList.toggle('hidden',!editing);current().querySelectorAll('.editable-text').forEach(x=>x.contentEditable=editing?'true':'false');current().querySelectorAll('.source-table td').forEach(x=>x.contentEditable=editing?'true':'false');current().querySelectorAll('.picture').forEach(x=>x.classList.remove('selected'));selectedImage=null;refreshList();document.getElementById('stageNote').textContent=editing?'Перетаскивайте слайды в списке слева или используйте кнопки «Вверх» и «Вниз». Переместить блок на слайде: Alt + перетаскивание.':'Номера обновляются вместе с порядком слайдов; HTML хранит изменения в этом браузере.';}
function updateEditables(){slides.forEach(s=>{s.querySelectorAll('.editable-text,.source-table td').forEach(x=>x.contentEditable='false')});if(editing){current().querySelectorAll('.editable-text,.source-table td').forEach(x=>x.contentEditable='true')}}
function addSlide(){const a=document.createElement('article');a.className='slide';a.dataset.title='Новый слайд';a.style.setProperty('--slide-bg','#F6F4EF');a.innerHTML='<div class="object text-object editable-text" data-sidebar-title="true" contenteditable="true" spellcheck="false" style="left:7%;top:10%;width:86%;height:12%;font-size:36px;font-weight:700;color:#1B2333"><div class="text-body" style="padding:0;justify-content:flex-start"><div class="para">Новый слайд</div></div></div><div class="object text-object editable-text" contenteditable="true" spellcheck="false" style="left:7%;top:27%;width:86%;height:50%;font-size:22px;color:#1B2333"><div class="text-body" style="padding:0;justify-content:flex-start"><div class="para">Нажмите здесь и добавьте содержание</div></div></div>';let num=document.createElement('div');num.className='object text-object';num.style.cssText='left:91%;top:94%;width:5%;height:4%;font-size:14px;color:#1B2333;text-align:right';num.innerHTML='<div class="text-body" style="padding:0;justify-content:flex-end"><div class="para" style="text-align:right"><span data-slide-number>1</span></div></div>';a.appendChild(num);stage.appendChild(a);slides=Array.from(stage.querySelectorAll('.slide'));setActive(slides.length-1);setEditing(true);refreshList();}
function addText(){let x=document.createElement('div');x.className='object text-object editable-text';x.contentEditable='true';x.spellcheck=false;x.style.cssText='left:12%;top:38%;width:55%;height:16%;font-size:24px;color:#1B2333;background:#ffffffcc;padding:10px';x.innerHTML='<div class="text-body" style="padding:0;justify-content:flex-start"><div class="para">Новый текст</div></div>';current().appendChild(x);x.focus();}
function replaceImage(file){if(!file)return;let fr=new FileReader();fr.onload=()=>{if(selectedImage){selectedImage.querySelector('img').src=fr.result}else{let box=document.createElement('div');box.className='object picture';box.style.cssText='left:36%;top:28%;width:28%;height:28%;overflow:hidden';box.innerHTML='<img alt="" src="'+fr.result+'" style="width:100%;height:100%;object-fit:contain">';current().appendChild(box);selectedImage=box;box.classList.add('selected')}save()};fr.readAsDataURL(file)}
function moveSlide(delta){let target=active+delta;if(target<0||target>=slides.length)return;const a=slides[active],b=slides[target];if(delta<0)stage.insertBefore(a,b);else stage.insertBefore(b,a);slides=Array.from(stage.querySelectorAll('.slide'));setActive(target);refreshList()}
function reorderSlides(from,to){if(from===to||from<0||to<0||from>=slides.length||to>=slides.length)return;const activeSlide=slides[active];const moved=slides.splice(from,1)[0];slides.splice(to,0,moved);slides.forEach(s=>stage.appendChild(s));active=slides.indexOf(activeSlide);slides.forEach((s,i)=>s.classList.toggle('active',i===active));renumber();refreshList();updateEditables();save()}
function download(){let clone=document.documentElement.cloneNode(true);clone.classList.remove('edit-mode');clone.querySelectorAll('.slide').forEach((s,i)=>s.classList.toggle('active',i===active));clone.querySelectorAll('[contenteditable]').forEach(x=>x.removeAttribute('contenteditable'));clone.querySelectorAll('.slide-link').forEach((b,i)=>b.classList.toggle('active',i===active));let text='<!doctype html>\n'+clone.outerHTML;let blob=new Blob([text],{type:'text/html;charset=utf-8'});let a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='Презентация_гимнастика.html';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000)}
function fullscreen(){if(!document.fullscreenElement)document.documentElement.requestFullscreen?.();else document.exitFullscreen?.()}
restore();slides=Array.from(stage.querySelectorAll('.slide'));setActive(0);updateEditables();
const ro=new ResizeObserver(()=>{const shell=stage.parentElement;const w=shell.clientWidth-28;stage.style.width=Math.min(1320,w)+'px'});ro.observe(stage.parentElement);
list.addEventListener('click',e=>{const b=e.target.closest('[data-go]');if(b){setEditing(false);setActive(Number(b.dataset.go));updateEditables()}});
list.addEventListener('dragstart',e=>{if(!editing)return;const b=e.target.closest('[data-go]');if(!b)return;e.dataTransfer.effectAllowed='move';e.dataTransfer.setData('text/plain',b.dataset.go);b.classList.add('dragging')});
list.addEventListener('dragend',e=>{const b=e.target.closest('[data-go]');if(b)b.classList.remove('dragging')});
list.addEventListener('dragover',e=>{if(editing&&e.target.closest('[data-go]'))e.preventDefault()});
list.addEventListener('drop',e=>{if(!editing)return;const b=e.target.closest('[data-go]');if(!b)return;e.preventDefault();const from=Number(e.dataTransfer.getData('text/plain'));const to=Number(b.dataset.go);reorderSlides(from,to)});
els.prev.onclick=()=>{setEditing(false);setActive(active-1);updateEditables()};els.next.onclick=()=>{setEditing(false);setActive(active+1);updateEditables()};els.edit.onclick=()=>{setEditing(!editing);updateEditables()};els.addText.onclick=addText;els.addImage.onclick=()=>{if(!selectedImage)els.file.click();else els.file.click()};els.file.onchange=()=>{replaceImage(els.file.files?.[0]);els.file.value=''};els.addSlide.onclick=addSlide;els.up.onclick=()=>moveSlide(-1);els.down.onclick=()=>moveSlide(1);els.download.onclick=download;els.present.onclick=fullscreen;
els.del.onclick=()=>{if(slides.length<=1)return;if(confirm('Удалить выбранный слайд?')){current().remove();slides=Array.from(stage.querySelectorAll('.slide'));setActive(Math.min(active,slides.length-1));updateEditables()}};
document.getElementById('helpToggle').onclick=()=>els.help.classList.toggle('hidden');document.getElementById('dismissHelp').onclick=()=>els.help.classList.add('hidden');
stage.addEventListener('click',e=>{if(!editing)return;const pic=e.target.closest('.picture');stage.querySelectorAll('.picture').forEach(x=>x.classList.remove('selected'));selectedImage=pic||null;if(pic)pic.classList.add('selected')});
stage.addEventListener('input',()=>{refreshList();save()});
let drag=null;stage.addEventListener('pointerdown',e=>{if(!editing||!e.altKey)return;let obj=e.target.closest('.object');if(!obj||obj.classList.contains('line-object'))return;const rect=stage.getBoundingClientRect();drag={obj,x:e.clientX,y:e.clientY,left:parseFloat(obj.style.left)||0,top:parseFloat(obj.style.top)||0,w:rect.width,h:rect.height};obj.setPointerCapture?.(e.pointerId);e.preventDefault()});stage.addEventListener('pointermove',e=>{if(!drag)return;const dx=(e.clientX-drag.x)/drag.w*100,dy=(e.clientY-drag.y)/drag.h*100;drag.obj.style.left=(drag.left+dx)+'%';drag.obj.style.top=(drag.top+dy)+'%'});stage.addEventListener('pointerup',()=>{if(drag){drag=null;save()}});
document.addEventListener('keydown',e=>{if(e.target.isContentEditable||['INPUT','TEXTAREA'].includes(e.target.tagName))return;if(e.key==='ArrowRight')setActive(active+1);if(e.key==='ArrowLeft')setActive(active-1);if(e.key.toLowerCase()==='f')fullscreen()});
})();
</script>
</body>
</html>
'@
  $html = $html.Replace('@@NAV@@', $nav.ToString()).Replace('@@DECK@@', $deck)
  [IO.File]::WriteAllText($output, $html, [Text.UTF8Encoding]::new($false))
  Write-Output "Created: $output"
  Write-Output "Slides: $($slides.Count)"
  Write-Output "File size: $([math]::Round((Get-Item -LiteralPath $output).Length / 1MB, 2)) MB"
} finally { $zip.Dispose() }
