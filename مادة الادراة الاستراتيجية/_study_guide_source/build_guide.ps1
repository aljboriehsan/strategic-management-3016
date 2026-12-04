# Builds the study guide (Windows + Microsoft Word only).
# Usage: powershell -ExecutionPolicy Bypass -File build_guide.ps1 -Work <this folder> -BaseDocx "<course folder>\Assignment 1.docx"
# Output goes to <Work>\out (ignored by git): guide_out.docx + page previews. Copy guide_out.docx over the study guide in the course folder.
param([string]$Work, [string]$BaseDocx, [string]$OutDir = '')
$ErrorActionPreference = 'Stop'
if ($OutDir -eq '') { $OutDir = Join-Path $Work 'out' }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
Get-ChildItem -LiteralPath $Work -Filter '*.png' | ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $OutDir -Force }
$src = Join-Path $Work 'guide_src.html'
$out = Join-Path $OutDir 'guide.html'
$docx = Join-Path $OutDir 'guide_out.docx'
function Stamp([string]$m) { "$m  [$(Get-Date -Format 'HH:mm:ss')]" }

$html = [IO.File]::ReadAllText($src, [Text.Encoding]::UTF8)
$f = "font-family:'Segoe UI'"
$tok = [ordered]@{
    '{AR}'   = "dir=""rtl"" style=""margin:0 0 4pt 0;text-align:right;$f;font-size:11pt;line-height:150%"""
    '{ARB}'  = "dir=""rtl"" style=""margin:0 6pt 3pt 0;text-align:right;$f;font-size:11pt;line-height:150%"""
    '{ARC}'  = "dir=""rtl"" style=""margin:0 0 4pt 0;text-align:center;$f;font-size:12pt;color:#444444"""
    '{EN}'   = "dir=""ltr"" style=""margin:0 0 5pt 0;text-align:left;$f;font-size:11pt;line-height:140%"""
    '{ENC}'  = "dir=""ltr"" style=""margin:4pt 0 4pt 0;text-align:center;$f;font-size:11pt"""
    '{SM}'   = "dir=""rtl"" style=""margin:3pt 0 3pt 0;text-align:right;$f;font-size:9pt;color:#666666"""
    '{TAG}'  = "dir=""ltr"" style=""margin:7pt 0 2pt 0;text-align:left;$f;font-size:9.5pt;font-weight:bold;color:#1E7B34"""
    '{H1}'   = "dir=""rtl"" style=""page-break-before:always;background:#1F4E79;color:white;$f;font-size:18pt;font-weight:bold;padding:5pt 8pt;margin:0 0 8pt 0;text-align:right"""
    '{H2}'   = "dir=""rtl"" style=""color:#1F4E79;$f;font-size:14pt;font-weight:bold;margin:14pt 0 5pt 0;text-align:right;border-bottom:solid #1F4E79 1.5pt;padding-bottom:2pt"""
    '{H3}'   = "dir=""rtl"" style=""color:#0B7A75;$f;font-size:11.5pt;font-weight:bold;margin:12pt 0 4pt 0;text-align:right"""
    '{TBLL}' = "dir=""ltr"" width=""100%"" cellspacing=""0"" cellpadding=""0"" style=""border-collapse:collapse;width:100%"""
    '{TBL}'  = "dir=""rtl"" width=""100%"" cellspacing=""0"" cellpadding=""0"" style=""border-collapse:collapse;width:100%"""
    '{THL}'  = "bgcolor=""#1F4E79"" style=""background:#1F4E79;color:white;font-weight:bold;border:solid #B8C2CC 1pt;padding:4pt 6pt;$f;font-size:10pt;text-align:left"""
    '{TH}'   = "bgcolor=""#1F4E79"" style=""background:#1F4E79;color:white;font-weight:bold;border:solid #B8C2CC 1pt;padding:4pt 6pt;$f;font-size:10pt;text-align:right"""
    '{TDL}'  = "style=""border:solid #B8C2CC 1pt;padding:4pt 6pt;$f;font-size:10pt;text-align:left;vertical-align:top"""
    '{TDC}'  = "style=""border:solid #B8C2CC 1pt;padding:4pt 6pt;$f;font-size:10pt;text-align:center;vertical-align:top"""
    '{TD}'   = "style=""border:solid #B8C2CC 1pt;padding:4pt 6pt;$f;font-size:10pt;text-align:right;vertical-align:top"""
    '{FLOW}' = "width=""12%"" bgcolor=""#EAF2FB"" style=""background:#EAF2FB;border:solid #1F5FA8 1.5pt;padding:4pt 2pt;$f;font-size:8pt;text-align:center;color:#1F4E79"""
    '{ARR}'  = "width=""2%"" style=""border:none;padding:0;$f;font-size:11pt;text-align:center;color:#1F5FA8;font-weight:bold"""
    '{GOV}'  = "bgcolor=""#E6F5F4"" style=""background:#E6F5F4;border:solid #0B7A75 1.5pt;padding:5pt;$f;font-size:10pt;text-align:center;color:#0B5A56"""
    '{SIDE}' = "style=""border:none;padding:3pt;$f;font-size:9.5pt;text-align:center;color:#0B7A75"""
}
foreach ($k in $tok.Keys) { $html = $html.Replace($k, $tok[$k]) }

$boxes = @{
    q    = @('#1F4E79', '#EAF2FB')
    want = @('#5B6770', '#F2F4F5')
    ans  = @('#1E7B34', '#EDF7EE')
    exp  = @('#C96A00', '#FFF5E6')
    skel = @('#6A3FA0', '#F4EEFA')
    link = @('#0B7A75', '#E6F5F4')
    warn = @('#B3261E', '#FDECEA')
    test = @('#8A6D00', '#FFFBE0')
}
foreach ($b in $boxes.Keys) {
    $a = $boxes[$b][0]; $t = $boxes[$b][1]
    $open = "<table dir=""rtl"" width=""100%"" cellspacing=""0"" cellpadding=""0"" style=""border-collapse:collapse;width:100%""><tr><td bgcolor=""$a"" style=""background:$a;border:solid $a 1pt;padding:3pt 8pt""><p dir=""rtl"" style=""margin:0;text-align:right;color:white;font-weight:bold;font-size:10.5pt;$f"">" + '$1' + "</p></td></tr><tr><td bgcolor=""$t"" style=""background:$t;border:solid $a 1pt;padding:6pt 9pt"">"
    $html = [regex]::Replace($html, "\[\[BOX:$b\|(.*?)\]\]", $open)
}
$html = $html.Replace('[[/BOX]]', '</td></tr></table><p style="margin:0;font-size:5pt;line-height:5pt">&nbsp;</p>')

$html = [regex]::Replace($html, '\[\[CH(\d):(.*?)\]\]', {
    param($m)
    $n = $m.Groups[1].Value; $d = $m.Groups[2].Value
    $c = '#1F5FA8'; if ($n -eq '2') { $c = '#0B7A75' }; if ($n -eq '3') { $c = '#A21C6B' }
    $txt = "Chapter $n"; if ($d -ne '') { $txt = "Chapter $n &middot; $d" }
    "<span style=""background:$c;color:white;font-weight:bold;font-size:9pt;font-family:'Segoe UI'"">&nbsp;&lrm;$txt&lrm;&nbsp;</span>"
})
$html = [regex]::Replace($html, '\{\{(.+?)\}\}', '<span style="background:#FFF3A3;font-weight:bold">$1</span>')
if ($html -match '\[\[|\{[A-Z0-9]+\}') { throw "unreplaced token: $($Matches[0])" }

# ---- direction handling done in the HTML itself (no slow COM loop) ----
$arab = New-Object System.Text.RegularExpressions.Regex ('[' + [string][char]0x0621 + '-' + [string][char]0x064A + ']')
function Test-Arabic([string]$s) { return $arab.IsMatch(([regex]::Replace($s, '<[^>]+>', ''))) }

# 1) wrap plain table-cell content in a paragraph that carries direction + font
$html = [regex]::Replace($html, '<td ([^>]*)>(.*?)</td>', {
    param($m)
    $attrs = $m.Groups[1].Value; $inner = $m.Groups[2].Value
    if ($inner.TrimStart().StartsWith('<p')) { return $m.Value }
    $align = 'right'; if ($attrs -match 'text-align:(\w+)') { $align = $Matches[1] }
    $fs = '10pt'; if ($attrs -match 'font-size:([\d.]+pt)') { $fs = $Matches[1] }
    $extra = ''
    if ($attrs -match '(?<![-\w])color:(#\w+|white)') { $extra += ";color:$($Matches[1])" }
    if ($attrs -match 'font-weight:bold') { $extra += ';font-weight:bold' }
    $dir = 'ltr'
    if (Test-Arabic $inner) { $dir = 'rtl' } elseif ($align -eq 'right') { $align = 'left' }
    "<td $attrs><p dir=""$dir"" style=""margin:0;text-align:$align;font-family:'Segoe UI';font-size:$fs$extra"">$inner</p></td>"
})
# 2) paragraphs / headings marked rtl but holding no Arabic become ltr + left
$html = [regex]::Replace($html, '<(p|h1|h2|h3) dir="rtl" style="([^"]*)">(.*?)</\1>', {
    param($m)
    if (Test-Arabic $m.Groups[3].Value) { return $m.Value }
    $st = $m.Groups[2].Value.Replace('text-align:right', 'text-align:left')
    "<$($m.Groups[1].Value) dir=""ltr"" style=""$st"">$($m.Groups[3].Value)</$($m.Groups[1].Value)>"
})
[IO.File]::WriteAllText($out, $html, (New-Object Text.UTF8Encoding($true)))
Stamp "html written: $((Get-Item -LiteralPath $out).Length) bytes"

# ---- Word: SaveAs is unusable on this machine right now, so fill a copy of an existing docx and Save ----
Copy-Item -LiteralPath $BaseDocx -Destination $docx -Force
$w = $null
for ($try = 1; $try -le 5 -and $null -eq $w; $try++) {
    try { $w = New-Object -ComObject Word.Application; Start-Sleep -Seconds 2; $pre = $w.Documents.Count; $w.DisplayAlerts = 0 }
    catch { $w = $null; Start-Sleep -Seconds 3 }
}
if ($null -eq $w) { throw 'Word is busy' }
$d = $null
try {
    $d = $w.Documents.Open($docx)
    [void]$d.Content.Delete()
    $d.Content.InsertFile($out, '', $false, $false)
    Stamp 'html inserted'
    $ps = $d.PageSetup
    $ps.PaperSize = 7
    $ps.TopMargin = 51; $ps.BottomMargin = 51; $ps.LeftMargin = 48; $ps.RightMargin = 48
    try { $d.ActiveWindow.View.Type = 3 } catch { "view: $($_.Exception.Message)" }

    for ($i = $d.InlineShapes.Count; $i -ge 1; $i--) {
        $s = $d.InlineShapes.Item($i)
        if ($s.Type -eq 4) { $s.LinkFormat.SavePictureWithDocument = $true; $s.LinkFormat.BreakLink() }
    }
    Stamp "images embedded: $($d.InlineShapes.Count)"

    # drop an empty trailing paragraph left by the base document
    $last = $d.Paragraphs.Item($d.Paragraphs.Count)
    if (($last.Range.Text -replace "[\r\a\s]", '') -eq '' -and $d.Paragraphs.Count -gt 1) { try { [void]$last.Range.Delete() } catch {} }

    try {
        foreach ($sid in -20, -21) { $st = $d.Styles.Item($sid); $st.ParagraphFormat.ReadingOrder = 0; $st.Font.Name = 'Segoe UI'; $st.Font.Size = 10.5 }
    } catch { "toc styles: $($_.Exception.Message)" }
    $r = $d.Content
    if ($r.Find.Execute('TOCPLACEHOLDER')) {
        $r.Text = ''
        [void]$d.TablesOfContents.Add($r, $true, 1, 2)
        Stamp 'toc added'
    } else { 'toc placeholder not found' }
    try { [void]$d.Sections.Item(1).Footers.Item(1).PageNumbers.Add(1); Stamp 'page numbers added' } catch { "page numbers: $($_.Exception.Message)" }
    $d.Repaginate()
    Stamp 'repaginated'
    if ($d.TablesOfContents.Count -gt 0) {
        $toc = $d.TablesOfContents.Item(1)
        $toc.Update()
        # headings are white-on-navy; TOC entries must not inherit the white colour
        $toc.Range.Font.Color = 7949855
        $toc.Range.Font.Shadow = 0
        Stamp 'toc updated'
    }
    $d.Save()
    Stamp 'saved'
    "pages=$($d.ComputeStatistics(2)) words=$($d.ComputeStatistics(0)) tables=$($d.Tables.Count) paragraphs=$($d.Paragraphs.Count)"
    for ($i = 1; $i -le $d.InlineShapes.Count; $i++) { $s = $d.InlineShapes.Item($i); "shape $i type=$($s.Type) $([math]::Round($s.Width))x$([math]::Round($s.Height))" }
    # page previews (Word's own rendering) for a visual check
    Add-Type -AssemblyName System.Drawing
    $find = @{ 'a5q' = 'Why is it important for organizations'; 'a5p6' = 'All these points lead to long-term success'; 'quiz' = 'Adopting a strategic plan that incorporates'; 'keys' = 'L ' + [char]0x2013 + ' A ' + [char]0x2013 + ' R ' + [char]0x2013 + ' S: Leadership' }
    $pages = @(1, 4, 5)
    foreach ($k in $find.Keys) { $fr = $d.Content; if ($fr.Find.Execute($find[$k])) { $pg = $fr.Information(3); "found $k on page $pg"; $pages += $pg } }
    # the flow diagram is the only 13-column table: render it on its own
    foreach ($t in $d.Tables) {
        if ($t.Columns.Count -eq 13) {
            $bits = $t.Range.EnhMetaFileBits
            $ms = New-Object IO.MemoryStream (, [byte[]]$bits)
            $mf = New-Object System.Drawing.Imaging.Metafile $ms
            $bw = 1000; $bh = [int]($bw * $mf.Height / $mf.Width)
            $bmp = New-Object System.Drawing.Bitmap $bw, $bh
            $gr = [System.Drawing.Graphics]::FromImage($bmp); $gr.Clear([System.Drawing.Color]::White); $gr.DrawImage($mf, 0, 0, $bw, $bh); $gr.Dispose()
            $bmp.Save((Join-Path $OutDir 'flow.png'), [System.Drawing.Imaging.ImageFormat]::Png)
            $bmp.Dispose(); $mf.Dispose(); $ms.Dispose()
            "flow table rendered, page $($t.Range.Information(3))"
            break
        }
    }
    foreach ($pg in ($pages | Sort-Object -Unique)) {
        [void]$w.Selection.GoTo(1, 1, $pg)
        $bits = $d.Bookmarks.Item('\page').Range.EnhMetaFileBits
        $ms = New-Object IO.MemoryStream (, [byte[]]$bits)
        $mf = New-Object System.Drawing.Imaging.Metafile $ms
        $bw = 1000; $bh = [int]($bw * $mf.Height / $mf.Width)
        $bmp = New-Object System.Drawing.Bitmap $bw, $bh
        $gr = [System.Drawing.Graphics]::FromImage($bmp); $gr.Clear([System.Drawing.Color]::White); $gr.DrawImage($mf, 0, 0, $bw, $bh); $gr.Dispose()
        $bmp.Save((Join-Path $OutDir "page_$pg.png"), [System.Drawing.Imaging.ImageFormat]::Png)
        $bmp.Dispose(); $mf.Dispose(); $ms.Dispose()
    }
    Stamp "previews: $(($pages | Sort-Object -Unique) -join ',')"
}
finally {
    if ($d) { $d.Close($false) }
    if ($pre -eq 0) { $w.Quit() }
}
Stamp "docx size: $((Get-Item -LiteralPath $docx).Length) bytes"
