param(
    [string]$SourcePath = 'C:\Users\Mike\Desktop\Chapter 11.tex',
    [string]$ArchivePath = 'C:\Users\Mike\Desktop\cap11.zip',
    [string]$Root = (Get-Location).Path
)

$ErrorActionPreference = 'Stop'
$figureDirectory = Join-Path $Root 'Figures\Chap_11'
$chapterPath = Join-Path $Root 'Chapters\chapter_11.html'
if (Test-Path $figureDirectory) { throw 'Figures\Chap_11 already exists; refusing to overwrite it.' }
if (Test-Path $chapterPath) { throw 'Chapters\chapter_11.html already exists; refusing to overwrite it.' }

Add-Type -AssemblyName System.IO.Compression.FileSystem
$source = Get-Content -Raw -Encoding UTF8 $SourcePath
$document = ($source -split '\\begin\{document\}', 2)[1] -split '\\end\{document\}', 2 | Select-Object -First 1
$script:Html = New-Object System.Text.StringBuilder
$script:Footnotes = New-Object 'System.Collections.Generic.List[string]'
$script:FootnoteBase = if ($document -match '\\setcounter\{footnote\}\{(\d+)\}') { [int]$Matches[1] } else { 0 }
$script:LabelTargets = @{}
$script:MathRepairs = @{ Dollar = 0; Brace = 0 }
$archiveImageBySource = @{
    1 = 1; 2 = 2; 4 = 3; 6 = 4; 8 = 5; 9 = 6; 10 = 7; 11 = 8
    12 = 9; 13 = 10; 14 = 11; 15 = 12; 16 = 13; 17 = 14
    19 = 15; 20 = 16; 21 = 17; 22 = 18; 23 = 19; 24 = 20
    25 = 21; 26 = 22
}

function Write-Html([string]$Text) {
    [void]$script:Html.AppendLine($Text)
}

function Get-Slug([string]$Text) {
    $Text = $Text.Replace('\( C_d \)', 'Cd')
    $Text = [regex]::Replace($Text, '\\\((.*?)\\\)', '$1')
    $Text = [regex]::Replace($Text, '\\[A-Za-z]+', ' ')
    $Text = $Text -replace '[{}_]', ' '
    $Words = [regex]::Matches($Text, '[A-Za-z0-9]+') | ForEach-Object {
        $Word = $_.Value
        if ($Word -cmatch '^[A-Z0-9]+$') { $Word }
        else { $Word.Substring(0, 1).ToUpperInvariant() + $Word.Substring(1) }
    }
    return ($Words -join '_')
}

function Repair-Math([string]$Text) {
    $Text = [regex]::Replace($Text, '\\nonumber\b', '')
    $Text = $Text.Replace('kg/kmol}}', 'kg/kmol}')
    return $Text
}

function Convert-Inline([string]$Text) {
    $Text = [regex]::Replace($Text, '\$(?!\$)([^$]*?)\$\$', [System.Text.RegularExpressions.MatchEvaluator]{
        param($Match)
        $script:MathRepairs.Dollar++
        return '$' + $Match.Groups[1].Value + '$'
    })

    $Math = New-Object 'System.Collections.Generic.List[string]'
    $HtmlParts = New-Object 'System.Collections.Generic.List[string]'
    $Text = [regex]::Replace($Text, '(?s)\\\(.*?\\\)|\\\[.*?\\\]|\$\$.*?\$\$|\$(?!\$)(?:\\.|[^$])*?(?<!\\)\$(?!\$)', [System.Text.RegularExpressions.MatchEvaluator]{
        param($Match)
        $Value = $Match.Value
        if ($Value.StartsWith('\(')) { $Value = '\(' + (Repair-Math $Value.Substring(2, $Value.Length - 4)) + '\)' }
        elseif ($Value.StartsWith('\[')) { $Value = '\[' + (Repair-Math $Value.Substring(2, $Value.Length - 4)) + '\]' }
        elseif ($Value.StartsWith('$$')) { $Value = '\[' + (Repair-Math $Value.Substring(2, $Value.Length - 4)) + '\]' }
        else { $Value = '\(' + (Repair-Math $Value.Substring(1, $Value.Length - 2)) + '\)' }
        $Math.Add($Value)
        return 'MATHPLACEHOLDER' + ($Math.Count - 1) + 'ENDMATHPLACEHOLDER'
    })

    $Text = [regex]::Replace($Text, '\\footnote\{([^{}]*)\}', [System.Text.RegularExpressions.MatchEvaluator]{
        param($Match)
        $script:Footnotes.Add($Match.Groups[1].Value.Trim())
        $Number = $script:FootnoteBase + $script:Footnotes.Count
        $HtmlParts.Add(('<sup id="fnref{0}"><a href="#fn{0}" role="doc-noteref">{0}</a></sup>' -f $Number))
        return 'HTMLPLACEHOLDER' + ($HtmlParts.Count - 1) + 'ENDHTMLPLACEHOLDER'
    })
    $Text = [regex]::Replace($Text, '\\ref\{([^}]+)\}', [System.Text.RegularExpressions.MatchEvaluator]{
        param($Match)
        $Key = $Match.Groups[1].Value
        if (-not $script:LabelTargets.ContainsKey($Key)) { throw "Unresolved LaTeX reference: $Key" }
        $Target = $script:LabelTargets[$Key]
        $Visible = if ($Target.Number) { $Target.Number } else { 'Table 1' }
        $HtmlParts.Add(('<a href="#{0}" data-reference-type="ref" data-reference="{1}">{2}</a>' -f $Target.Id, $Key, $Visible))
        return 'HTMLPLACEHOLDER' + ($HtmlParts.Count - 1) + 'ENDHTMLPLACEHOLDER'
    })
    $Text = [regex]::Replace($Text, '(?i)\b(equation)\s*(\(?\s*11\.\d+\s*\)?)', [System.Text.RegularExpressions.MatchEvaluator]{
        param($Match)
        $Number = [regex]::Match($Match.Groups[2].Value, '11\.(\d+)').Groups[1].Value
        $HtmlParts.Add(('<a href="#equation-11-{0}">{1}</a>' -f $Number, [Net.WebUtility]::HtmlEncode($Match.Value)))
        return 'HTMLPLACEHOLDER' + ($HtmlParts.Count - 1) + 'ENDHTMLPLACEHOLDER'
    })
    $Text = [regex]::Replace($Text, '(?i)\b(Figures?)\s+((?:\d+(?:\s*(?:,|and|to|[-–])\s*\d+)*))', [System.Text.RegularExpressions.MatchEvaluator]{
        param($Match)
        $LinkedNumbers = [regex]::Replace($Match.Groups[2].Value, '\d+', [System.Text.RegularExpressions.MatchEvaluator]{
            param($NumberMatch)
            $Number = $NumberMatch.Value
            if ($script:FigureIdsByNumber.ContainsKey([int]$Number)) {
                return '<a href="#{0}">{1}</a>' -f $script:FigureIdsByNumber[[int]$Number], $Number
            }
            return $Number
        })
        $HtmlParts.Add($Match.Groups[1].Value + ' ' + $LinkedNumbers)
        return 'HTMLPLACEHOLDER' + ($HtmlParts.Count - 1) + 'ENDHTMLPLACEHOLDER'
    })
    foreach ($Formatting in @(@('textbf', 'strong'), @('textit', 'em'), @('textsuperscript', 'sup'))) {
        $Command = $Formatting[0]
        $Tag = $Formatting[1]
        $Text = [regex]::Replace($Text, ('\\' + $Command + '\{([^{}]*)\}'), [System.Text.RegularExpressions.MatchEvaluator]{
            param($Match)
            $HtmlParts.Add(('<{0}>{1}</{0}>' -f $Tag, [Net.WebUtility]::HtmlEncode($Match.Groups[1].Value)))
            return 'HTMLPLACEHOLDER' + ($HtmlParts.Count - 1) + 'ENDHTMLPLACEHOLDER'
        })
    }
    $Text = [regex]::Replace($Text, '\\(?:noindent|newpage)\b', '')
    $Text = [regex]::Replace($Text, '\\(?:vspace|hspace)\{[^}]*\}', '')
    $Text = [regex]::Replace($Text, '\\columnbreak\b', '<br />')
    $Text = $Text.Replace('\&', '&').Replace('\%', '%').Replace('\$', '$').Replace('\_', '_').Replace('\,', ' ').Replace('~', [string][char]0xA0)
    $Text = [Net.WebUtility]::HtmlEncode($Text)
    $Text = [regex]::Replace($Text, '\\\\', '<br />')
    for ($Index = 0; $Index -lt $HtmlParts.Count; $Index++) {
        $Text = $Text.Replace(('HTMLPLACEHOLDER{0}ENDHTMLPLACEHOLDER' -f $Index), $HtmlParts[$Index])
    }
    for ($Index = 0; $Index -lt $Math.Count; $Index++) {
        $Text = $Text.Replace(('MATHPLACEHOLDER{0}ENDMATHPLACEHOLDER' -f $Index), $Math[$Index])
    }
    return $Text
}

function Render-SeparatorFactorTable {
    Write-Html '<table id="table-4">'
    Write-Html '<caption>Table 4: K-Factor Values for Vertical and Horizontal Vessels</caption>'
    Write-Html '<thead><tr><th>Vessel orientation</th><th>K (m/s)</th></tr></thead>'
    Write-Html '<tbody>'
    Write-Html '<tr><td>Vertical</td><td>0,055&ndash;0,107</td></tr>'
    Write-Html '<tr><td>Horizontal</td><td>0,122&ndash;0,152</td></tr>'
    Write-Html '</tbody></table>'
}

function Render-OilResidenceTable {
    Write-Html '<table id="table-5">'
    Write-Html '<caption>Table 5: Oil Density and Recommended Residence Time</caption>'
    Write-Html '<thead><tr><th>Density</th><th>Oil temperature</th><th>Residence time (min)</th></tr></thead>'
    Write-Html '<tbody>'
    Write-Html '<tr><td>&lt; 0,85 (light oil)</td><td>&mdash;</td><td>3&ndash;5</td></tr>'
    Write-Html '<tr><td rowspan="3">&gt; 0,85 (heavy oil)</td><td>&gt; 100 &deg;F</td><td>5&ndash;10</td></tr>'
    Write-Html '<tr><td>80&ndash;100 &deg;F</td><td>10&ndash;20</td></tr>'
    Write-Html '<tr><td>60&ndash;80 &deg;F</td><td>20&ndash;30</td></tr>'
    Write-Html '</tbody></table>'
}

function Render-Text([string]$Chunk) {
    $Chunk = [regex]::Replace($Chunk, '\\(?:begin|end)\{(?:multicols|center|quote)\}(?:\{[^}]*\})?', '')
    $Chunk = [regex]::Replace($Chunk, '\\(?:renewcommand|setcounter)\{[^}]*\}(?:\{[^}]*\})?', '')
    foreach ($Paragraph in [regex]::Split($Chunk.Trim(), '\r?\n[ \t]*\r?\n+')) {
        $Text = $Paragraph.Trim()
        if (-not $Text) { continue }
        $Text = [regex]::Replace($Text, '\\(?:noindent|newpage)\b', '').Trim()
        $Text = [regex]::Replace($Text, '\\(?:vspace|hspace)\{[^}]*\}', '').Trim()
        if ($Text -match '^\\section\*?\{CHAPTER 11 FISCAL AND LEGAL ASPECTS\}$') { continue }
        if ($Text -match '^\\textbf\{(11\.\d+(?:\.\d+)?\s+.*?)\}$') {
            $Title = $Matches[1].ToUpperInvariant()
            $Level = if ($Title -match '^11\.\d+\.\d+') { 3 } else { 2 }
            Write-Html ('<h{0}>{1}</h{0}>' -f $Level, (Convert-Inline $Title))
            continue
        }
        if ($Text -match '^\\textit\{(11\.\d+\.\d+\s+[^}]*)\}') {
            $Title = $Matches[1].ToUpperInvariant()
            $Remainder = $Text.Substring($Matches[0].Length)
            Write-Html ('<h3>{0}{1}</h3>' -f (Convert-Inline $Title), (Convert-Inline $Remainder))
            continue
        }
        if ($Text -match '^\\textbf\{Nomenclature\}$') {
            Write-Html '<h3>NOMENCLATURE</h3>'
            continue
        }
        if ($Text -match '^\\textbf\{Bibliographic References\}$') {
            Write-Html '<h2>BIBLIOGRAPHIC REFERENCES</h2>'
            continue
        }
        if ($Text -match '^\\textbf\{EXERCISES\}$') {
            Write-Html '<p class="section-break"><strong>EXERCISES</strong></p>'
            continue
        }
        if ($Text -match '^\\textbf\{Resolution\}$') {
            Write-Html '<h3>RESOLUTION</h3>'
            continue
        }
        if ($Text.TrimStart().StartsWith('\bigg(') -and $Text.Contains('\frac')) {
            Write-Html ('<div class="equation" id="equation-11-unumbered-1">\[{0}\]</div>' -f (Repair-Math $Text.Trim()))
            continue
        }
        $Rendered = Convert-Inline ($Text -replace '\s+', ' ')
        if ($Rendered.Trim()) {
            Write-Html ('<p>{0}</p>' -f $Rendered)
            if ($Text -match 'production test separator is used') {
                Render-SeparatorFactorTable
                Write-Html '<p>Table <a href="#table-4">4</a> lists the K-factor values for vertical and horizontal vessels.</p>'
            } elseif ($Text -match 'oil.water interface measurement is performed using a measuring tape') {
                Render-OilResidenceTable
                Write-Html '<p>Recommended oil residence times by density and temperature are shown in Table <a href="#table-5">5</a>.</p>'
            }
        }
    }
}

function Render-List([string]$Block, [string]$Environment) {
    if (-not ([regex]::IsMatch($Block, '\\item\b'))) {
        $Contents = [regex]::Replace($Block, '\\(?:begin|end)\{itemize\*?\}', '')
        $Contents = [regex]::Replace($Contents, '\\columnbreak\b', '')
        Write-Html '<div class="columns nomenclature">'
        Write-Html '<ul>'
        foreach ($Line in ($Contents -split '\\\\')) {
            $Line = ($Line -replace ' -- ', ' - ').Trim()
            if ($Line) { Write-Html ('<li>{0}</li>' -f (Convert-Inline $Line)) }
        }
        Write-Html '</ul>'
        Write-Html '</div>'
        return
    }
    $Tag = if ($Environment -eq 'enumerate') { 'ol' } else { 'ul' }
    Write-Html ('<{0}>' -f $Tag)
    $Items = [regex]::Matches($Block, '(?s)\\item\s*(.*?)(?=\\item|\\end\{|$)')
    foreach ($Item in $Items) {
        $Text = ($Item.Groups[1].Value -replace '\s+', ' ').Trim()
        if ($Text) { Write-Html ('<li>{0}</li>' -f (Convert-Inline $Text)) }
    }
    Write-Html ('</{0}>' -f $Tag)
}

function Render-Table([string]$Block) {
    $Caption = [regex]::Match($Block, '\\caption\*?\{([^{}]*)\}')
    $Tabular = [regex]::Match($Block, '(?s)\\begin\{tabular\}\{[^}]*\}(.*?)\\end\{tabular\}')
    if (($Block -replace '\s+', ' ') -match '3D Seismic.*Exploratory Well.*Minimum Stratigraphic Objective.*Extended Well Test') {
        Write-Html '<table class="mep-table">'
        Write-Html '<thead><tr><th><em>3D Seismic (km<sup>2</sup>)<br />(see if 2 must be removed)</em></th><th><em>Exploratory Well (units)</em></th><th><em>Minimum Stratigraphic Objective</em></th><th><em>Extended Well Test</em></th></tr></thead>'
        Write-Html '<tbody><tr><td>1.547,00</td><td>2</td><td>Itapema Fm<br />(Barremian/Eoaptian)</td><td>1</td></tr></tbody>'
        Write-Html '</table>'
        return
    }
    $IsDensityUncertaintyTable = -not $Caption.Success -and ($Block -replace '\s+', ' ') -match '(?i)Uncertainty.*Nominal'
    $TableAttributes = if ($IsDensityUncertaintyTable) { ' id="table-3"' } else { '' }
    Write-Html ('<table{0}>' -f $TableAttributes)
    if ($Caption.Success) {
        $Text = $Caption.Groups[1].Value.Trim()
        $Text = [regex]::Replace($Text, '^(Table\s+\d+)\s+(?!:)', '$1: ')
        Write-Html ('<caption>{0}</caption>' -f (Convert-Inline $Text))
    } elseif ($IsDensityUncertaintyTable) {
        Write-Html '<caption>Table 3: Contributions to Density Measurement Uncertainty</caption>'
    }
    if ($Tabular.Success) {
        foreach ($Row in ($Tabular.Groups[1].Value -split '\\\\')) {
            $Row = [regex]::Replace($Row, '\\(?:hline|cline\{[^}]*\})', '').Trim()
            if (-not $Row) { continue }
            Write-Html '<tr>'
            foreach ($Cell in ($Row -split '&')) {
                $Cell = $Cell.Trim()
                $Colspan = ''
                if ($Cell -match '^\\multicolumn\{(\d+)\}\{[^}]*\}\{(.*)\}$') {
                    $Colspan = ' colspan="{0}"' -f $Matches[1]
                    $Cell = $Matches[2]
                }
                Write-Html ('<td{0}>{1}</td>' -f $Colspan, (Convert-Inline ($Cell -replace '\s+', ' ')))
            }
            Write-Html '</tr>'
        }
    }
    Write-Html '</table>'
}

$FigureMatches = [regex]::Matches($document, '(?s)\\begin\{figure\}(.*?)\\end\{figure\}')
$script:FigureRecords = New-Object 'System.Collections.Generic.List[object]'
$script:FigureIdsByNumber = @{}
$FigureNumber = 0
foreach ($Match in $FigureMatches) {
    $Block = $Match.Groups[1].Value
    $Caption = [regex]::Match($Block, '\\caption(\*)?\{([^{}]*)\}')
    $Image = [regex]::Match($Block, '\\includegraphics(?:\[([^]]*)\])?\{([^}]+)\}')
    $Label = [regex]::Match($Block, '\\label\{([^}]+)\}')
    if ($Caption.Success -and -not $Caption.Groups[1].Success) { $FigureNumber++ }
    $Number = if ($Caption.Success -and -not $Caption.Groups[1].Success) { $FigureNumber } else { $null }
    $Id = if ($Label.Success) { $Label.Groups[1].Value } elseif ($Number) { "figure-$Number" } else { 'figure-unnumbered-' + ($script:FigureRecords.Count + 1) }
    if ($Number) { $script:FigureIdsByNumber[$Number] = $Id }
    $ImageNo = $null
    if ($Image.Success -and $Image.Groups[2].Value -match '(?:image|imagem)(\d+)') { $ImageNo = [int]$Matches[1] }
    if ($Label.Success) { $script:LabelTargets[$Label.Groups[1].Value] = @{ Id = $Id; Number = $Number } }
    $script:FigureRecords.Add(@{
        Block = $Match.Value; Caption = if ($Caption.Success) { $Caption.Groups[2].Value.Trim() } else { $null }
        Starred = ($Caption.Success -and $Caption.Groups[1].Success)
        Image = if ($Image.Success) { $Image.Groups[2].Value } else { $null }
        Options = if ($Image.Success) { $Image.Groups[1].Value } else { '' }
        ImageNo = $ImageNo; Number = $Number; Id = $Id
    })
}
$script:ArchiveImageBySource = $archiveImageBySource
$script:FigureDirectory = $figureDirectory
$script:Zip = [IO.Compression.ZipFile]::OpenRead($ArchivePath)

function Render-Figure([hashtable]$Record) {
    $Caption = $Record.Caption
    if (-not $Caption) {
        $Caption = if ($Record.ImageNo -eq 3) { 'Production Sharing Contract' } else { 'Development Plan' }
    }
    $ArchiveNumber = $script:ArchiveImageBySource[[int]$Record.ImageNo]
    $RelativeImage = $null
    if ($null -ne $ArchiveNumber) {
        $Entries = @($script:Zip.Entries | Where-Object { $_.FullName -match ('^Figure\s+' + $ArchiveNumber + '\s') })
        if ($Entries.Count -ne 1) { throw "Expected one ZIP image for source image $($Record.ImageNo); found $($Entries.Count)." }
        $Extension = [IO.Path]::GetExtension($Entries[0].FullName).ToLowerInvariant()
        $Slug = Get-Slug $Caption
        if ($Record.Number) { $Name = 'Figure_{0}_{1}{2}' -f $Record.Number, $Slug, $Extension }
        elseif ($Record.Starred) { $Name = 'Table_1_{0}{1}' -f $Slug, $Extension }
        else { $Name = 'Supplement_{0}{1}' -f $Record.ImageNo, $Extension }
        New-Item -ItemType Directory -Path $script:FigureDirectory -Force | Out-Null
        $InputStream = $Entries[0].Open()
        try {
            $OutputStream = [IO.File]::Create((Join-Path $script:FigureDirectory $Name))
            try { $InputStream.CopyTo($OutputStream) } finally { $OutputStream.Dispose() }
        } finally { $InputStream.Dispose() }
        $RelativeImage = 'Figures/Chap_11/' + $Name
    }
    if ($Record.Starred) {
        $Caption = [regex]::Replace($Caption, '^(Table\s+\d+)\s+(?!:)', '$1: ')
    }
    $Width = 70
    if ($Record.Options -match 'width=([0-9.]+)\\linewidth') { $Width = [int][Math]::Round([double]$Matches[1] * 100) }
    Write-Html ('<figure id="{0}" data-latex-placement="h">' -f [Net.WebUtility]::HtmlEncode($Record.Id))
    if ($RelativeImage) {
        Write-Html ('<img src="{0}" alt="{1}" style="width:{2}%" />' -f $RelativeImage, [Net.WebUtility]::HtmlEncode($Caption), $Width)
    } else {
        Write-Html '<p class="missing-figure">Image not included in the supplied cap11.zip archive.</p>'
    }
    if ($Record.Starred) { Write-Html ('<figcaption>{0}</figcaption>' -f (Convert-Inline $Caption)) }
    elseif ($Record.Number) { Write-Html ('<figcaption>Figure {0}: {1}</figcaption>' -f $Record.Number, (Convert-Inline $Caption)) }
    else { Write-Html ('<figcaption>{0}</figcaption>' -f (Convert-Inline $Caption)) }
    Write-Html '</figure>'
}

function Render-Equation([string]$Formula, [int]$Number = 0, [string]$Id = '') {
    $Formula = Repair-Math $Formula.Trim()
    if ($Number -gt 0) {
        $Id = 'equation-11-' + $Number
        $Formula += ' \tag{11.' + $Number + '}'
    }
    Write-Html ('<div class="equation" id="{0}">\[{1}\]</div>' -f $Id, $Formula)
}

Write-Html '<!DOCTYPE html>'
Write-Html '<html lang="en">'
Write-Html '<head>'
Write-Html '  <meta charset="utf-8" />'
Write-Html '  <meta name="viewport" content="width=device-width, initial-scale=1.0" />'
Write-Html '  <title>Chapter 11 - Fiscal and Legal Aspects</title>'
Write-Html '  <base href="../" />'
Write-Html '  <link rel="stylesheet" href="style.css">'
Write-Html '  <script>window.MathJax = { loader: { load: ["[tex]/upgreek"] }, tex: { packages: {"[+]": ["upgreek"]}, inlineMath: [["\\(", "\\)"]], displayMath: [["\\[", "\\]"]], tags: "ams", useLabelIds: true } };</script>'
Write-Html '  <script async src="https://cdn.jsdelivr.net/npm/mathjax@3/es5/tex-mml-chtml.js"></script>'
Write-Html '</head>'
Write-Html '<body>'
Write-Html '<div class="chapter-11">'
Write-Html '<h1 class="unnumbered" id="chapter-11-fiscal-legal-aspects">CHAPTER 11 FISCAL AND LEGAL ASPECTS</h1>'

$DocumentBody = [regex]::Replace($document, '\\section\*\{CHAPTER 11 FISCAL AND LEGAL ASPECTS\}', '')
$DocumentBody = $DocumentBody.Replace('\renewcommand{\theequation}{11.\arabic{equation}}', '')
$DocumentBody = [regex]::Replace($DocumentBody, '(?s)(\\begin\{enumerate\}.*?)(?=\\textbf\{Bibliographic References\})', '$1\end{enumerate}' + "`n`n")
$Special = [regex]::Matches($DocumentBody, '(?s)\\begin\{(figure|equation\*?|table|itemize\*?|enumerate)\}.*?\\end\{\1\}')
$FigureIndex = 0
$EquationCount = 0
$StarCount = 0
$Cursor = 0
for ($Index = 0; $Index -lt $Special.Count; $Index++) {
    $Match = $Special[$Index]
    Render-Text $DocumentBody.Substring($Cursor, $Match.Index - $Cursor)
    $Environment = $Match.Groups[1].Value
    if ($Environment -eq 'figure') {
        Render-Figure $script:FigureRecords[$FigureIndex]
        $FigureIndex++
    } elseif ($Environment -eq 'table') {
        Render-Table $Match.Value
    } elseif ($Environment -like 'itemize*' -or $Environment -eq 'enumerate') {
        Render-List $Match.Value $Environment
    } elseif ($Environment -eq 'equation') {
        $EquationCount++
        $Formula = $Match.Groups[0].Value -replace '(?s)^.*?\\begin\{equation\}|\\end\{equation\}.*$', ''
        if ($Formula.TrimEnd().EndsWith('+') -and $Index + 1 -lt $Special.Count -and $Special[$Index + 1].Groups[1].Value -eq 'equation*') {
            $NextMatch = $Special[$Index + 1]
            $Gap = $DocumentBody.Substring($Match.Index + $Match.Length, $NextMatch.Index - ($Match.Index + $Match.Length))
            if (-not $Gap.Trim()) {
                $NextFormula = $NextMatch.Value -replace '(?s)^.*?\\begin\{equation\*\}|\\end\{equation\*\}.*$', ''
                $LeftPart = $Formula.TrimEnd().TrimEnd('+').TrimEnd()
                $Parts = $LeftPart -split '=', 2
                if ($Parts.Count -eq 2) {
                    $Formula = '\begin{aligned}' + $Parts[0] + ' &=' + $Parts[1] + ' + \\' + ' &\quad ' + $NextFormula.Trim() + '\end{aligned}'
                } else { $Formula = $LeftPart + ' + ' + $NextFormula.Trim() }
                $Cursor = $NextMatch.Index + $NextMatch.Length
                $Index++
                Render-Equation $Formula $EquationCount
                continue
            }
        }
        Render-Equation $Formula $EquationCount
    } else {
        $StarCount++
        $Formula = $Match.Value -replace '(?s)^.*?\\begin\{equation\*\}|\\end\{equation\*\}.*$', ''
        Render-Equation $Formula 0 ('equation-11-unumbered-' + $StarCount)
    }
    $Cursor = $Match.Index + $Match.Length
}
Render-Text $DocumentBody.Substring($Cursor)

if ($script:Footnotes.Count) {
    Write-Html '<section id="footnotes" class="footnotes footnotes-end-of-document" role="doc-endnotes" aria-label="Footnotes">'
    Write-Html '<hr /><ol>'
    for ($Index = 0; $Index -lt $script:Footnotes.Count; $Index++) {
        $Number = $script:FootnoteBase + $Index + 1
        Write-Html ('<li id="fn{0}"><p>{1}<a href="#fnref{0}" class="footnote-back" role="doc-backlink" aria-label="Back to footnote reference">&#8617;&#65038;</a></p></li>' -f $Number, (Convert-Inline $script:Footnotes[$Index]))
    }
    Write-Html '</ol></section>'
}
Write-Html '</div>'
Write-Html '</body>'
Write-Html '</html>'

$script:Zip.Dispose()
$HtmlOutput = [regex]::Replace($script:Html.ToString(), '(Figures?)(?:&#160;|&nbsp;|\s+)<a\b([^>]*)>(\d+)</a>', '<a$2>$1&#160;$3</a>')
$HtmlOutput = [regex]::Replace($HtmlOutput, '(<a\b[^>]*>Figures&#160;\d+</a>)(\s+(?:and|to)\s+)<a\b([^>]*)>(\d+)</a>', '$1<a$3>$2$4</a>')
[IO.File]::WriteAllText($chapterPath, $HtmlOutput, (New-Object System.Text.UTF8Encoding($false)))
$Copied = if (Test-Path $figureDirectory) { @(Get-ChildItem -File $figureDirectory).Count } else { 0 }
$Missing = @($script:FigureRecords | Where-Object { $null -eq $archiveImageBySource[[int]$_.ImageNo] }).Count
Write-Output "Created $chapterPath with $FigureIndex figures ($Copied images copied, $Missing missing), $EquationCount numbered equations, and $($script:Footnotes.Count) footnotes."
