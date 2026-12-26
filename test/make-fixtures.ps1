# Builds the test documents with Microsoft Word. For each one it saves the document with
# out-of-date fields, then lets Word update every field and records what Word wrote.
# Only needed to change the fixtures: the tests read the saved files.
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'fixtures'
New-Item -ItemType Directory -Force $out | Out-Null

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

function Add-Paragraph($doc, $text, [int]$style = -1) {
    $doc.Content.InsertParagraphAfter()
    $range = $doc.Paragraphs.Item($doc.Paragraphs.Count - 1).Range
    $range.InsertBefore($text)
    $range.Style = $doc.Styles.Item([int]$style)
}

# Writes the same fields that Word's Insert Caption writes.
function Write-Caption($doc, $range, $label, $title, $chapter) {
    $range.Style = $doc.Styles.Item(-35)
    $codes = @("SEQ $label \* ARABIC")
    if ($chapter) { $codes = @('STYLEREF 1 \s', "SEQ $label \* ARABIC \s 1") }
    $range.InsertBefore("$label ")
    $end = $range.Duplicate
    if ($end.Text.EndsWith("`r")) { $null = $end.MoveEnd(1, -1) }
    foreach ($code in $codes) {
        $end.Collapse(0)
        if ($code -ne $codes[0]) { $end.InsertAfter('-'); $end.Collapse(0) }
        $field = $doc.Fields.Add($end, -1, $code, $false)
        $end = $field.Result
        $end.Collapse(0)
        $null = $end.Move(1, 1)
    }
    $end.InsertAfter(". $title")
}

function Add-Caption($doc, $label, $title, $chapter = $false) {
    Add-Paragraph $doc ''
    $range = $doc.Paragraphs.Item($doc.Paragraphs.Count - 1).Range
    Write-Caption $doc $range $label $title $chapter
}

# Replaces the marker text with a cross-reference. Kind 3 is "label and number",
# -1 the whole caption or heading text, -4 the full heading number, 7 the page.
function Set-Reference($doc, $marker, $type, $kind, $item, $story = 1) {
    $range = $doc.StoryRanges.Item($story)
    if (-not $range.Find.Execute($marker)) { throw "marker $marker not found" }
    $range.Text = ''
    try { $range.InsertCrossReference($type, $kind, $item, $true) }
    catch { throw "$marker ($type $item): $_; items: $($doc.GetCrossReferenceItems($type) -join ' | ')" }
}

function Remove-Paragraph($doc, $text) {
    $range = $doc.Content
    if (-not $range.Find.Execute($text)) { throw "$text not found" }
    $range.Paragraphs.Item(1).Range.Delete() | Out-Null
}

function Get-Fields($doc) {
    foreach ($first in $doc.StoryRanges) {
        $story = $first
        while ($story) {
            foreach ($field in $story.Fields) {
                [ordered]@{
                    story  = [int]$story.StoryType
                    code   = $field.Code.Text.Trim()
                    result = $field.Result.Text
                }
            }
            $story = $story.NextStoryRange
        }
    }
}

function Save-Fixture($doc, $name) {
    $doc.RemovePersonalInformation = $true
    $path = Join-Path $out "$name.docx"
    $doc.SaveAs2([string]$path, 16)
    foreach ($pass in 1..2) {
        foreach ($first in $doc.StoryRanges) {
            $story = $first
            while ($story) { $story.Fields.Update() | Out-Null; $story = $story.NextStoryRange }
        }
    }
    $json = ConvertTo-Json @(Get-Fields $doc) -Depth 4
    [IO.File]::WriteAllText((Join-Path $out "$name.word.json"), $json)
    $doc.Close([ref]0)
    Write-Output "$name saved"
}

try {
    # A report: a figure added, a figure deleted, a table moved.
    $doc = $word.Documents.Add()
    Add-Paragraph $doc 'Site survey' -2
    Add-Paragraph $doc 'The gauges sit upstream of the weir, as [a] shows. Their readings are in [t].'
    Add-Caption $doc 'Figure' 'Gauge positions'
    Add-Paragraph $doc 'Flow peaked in March ([b]) and the bank gave way in April ([c]).'
    Add-Caption $doc 'Figure' 'Daily flow'
    Add-Caption $doc 'Figure' 'Bank after the slip'
    Add-Paragraph $doc 'Results' -2
    Add-Caption $doc 'Table' 'Gauge readings'
    Add-Caption $doc 'Table' 'Repair costs'
    Add-Paragraph $doc 'Figure 1 was drawn in March and Figure 3 also shows the fence line. The photographs in Figure 9 were taken in May. See [h] on page [p].'
    Add-Paragraph $doc 'The costs do not include labour.[n]'
    $mark = $doc.Content; $null = $mark.Find.Execute('[n]'); $mark.Text = ''
    $doc.Footnotes.Add($mark).Range.Text = 'Compare with [f].'
    Set-Reference $doc '[a]' 'Figure' 3 1
    Set-Reference $doc '[t]' 'Table' 3 1
    Set-Reference $doc '[b]' 'Figure' 3 2
    Set-Reference $doc '[c]' 'Figure' 3 3
    Set-Reference $doc '[h]' 1 -1 1
    Set-Reference $doc '[p]' 1 7 1
    Set-Reference $doc '[f]' 'Figure' 3 1 2
    $flow = $doc.Content; $null = $flow.Find.Execute('The gauges sit')
    $flow.InsertParagraphBefore()
    Write-Caption $doc $flow.Paragraphs.Item(1).Range 'Figure' 'The weir'
    Remove-Paragraph $doc 'Daily flow'
    Save-Fixture $doc 'report'

    # Numbered headings and captions with chapter numbers.
    $doc = $word.Documents.Add()
    $template = $doc.ListTemplates.Add($true, 'Chapters')
    foreach ($level in 1..3) {
        $list = $template.ListLevels.Item($level)
        $list.NumberFormat = (1..$level | ForEach-Object { "%$_" }) -join '.'
        $list.NumberStyle = 0
        $list.StartAt = 1
        $list.LinkedStyle = $doc.Styles.Item(-1 - $level).NameLocal
    }
    Add-Paragraph $doc 'Introduction' -2
    Add-Paragraph $doc 'The method is in section [m] and the maps are in [x] and [y].'
    Add-Paragraph $doc 'Scrapped chapter' -2
    Add-Paragraph $doc 'Method' -2
    Add-Paragraph $doc 'Sampling' -3
    Add-Paragraph $doc 'Field notes' -4
    Add-Caption $doc 'Figure' 'North map' $true
    Add-Caption $doc 'Figure' 'South map' $true
    Add-Paragraph $doc 'Discussion' -2
    Add-Caption $doc 'Figure' 'Combined map' $true
    Add-Paragraph $doc 'Section [s] and [z] agree.'
    # An appendix whose heading has no number.
    Add-Paragraph $doc 'Appendix' -2
    $doc.Paragraphs.Item($doc.Paragraphs.Count - 1).Range.ListFormat.RemoveNumbers()
    Add-Caption $doc 'Figure' 'Raw data' $true
    Add-Paragraph $doc 'The data in [k] is in heading [u].'
    $doc.Fields.Update() | Out-Null
    Set-Reference $doc '[k]' 'Figure' 3 4
    Set-Reference $doc '[u]' 1 -4 7
    Set-Reference $doc '[m]' 1 -4 5
    Set-Reference $doc '[x]' 'Figure' 3 1
    Set-Reference $doc '[y]' 'Figure' 3 2
    Set-Reference $doc '[s]' 1 -4 4
    Set-Reference $doc '[z]' 'Figure' 3 3
    Remove-Paragraph $doc 'Scrapped chapter'
    Save-Fixture $doc 'chapters'

    # Contract clauses: 1. / (a) / (i), with a clause removed.
    $doc = $word.Documents.Add()
    $template = $doc.ListTemplates.Add($true, 'Clauses')
    foreach ($level in 1..3) {
        $list = $template.ListLevels.Item($level)
        $list.NumberFormat = ('%1.', '(%2)', '(%3)')[$level - 1]
        $list.NumberStyle = (0, 4, 2)[$level - 1]
        $list.StartAt = 1
        $list.LinkedStyle = $doc.Styles.Item(-1 - $level).NameLocal
    }
    Add-Paragraph $doc 'Definitions' -2
    Add-Paragraph $doc 'Deposit' -2
    Add-Paragraph $doc 'Payment' -2
    Add-Paragraph $doc 'Invoices' -3
    Add-Paragraph $doc 'Late payment' -3
    Add-Paragraph $doc 'Interest' -4
    Add-Paragraph $doc 'Full [w], own [n], relative [r], above [q].'
    Set-Reference $doc '[w]' 1 -4 6
    Set-Reference $doc '[n]' 1 -3 6
    Set-Reference $doc '[r]' 1 -2 6
    Set-Reference $doc '[q]' 1 15 3
    Remove-Paragraph $doc 'Deposit'
    Save-Fixture $doc 'clauses'

    # A caption in a text box, an emptied bookmark, and a bookmark that swallowed a paragraph.
    $doc = $word.Documents.Add()
    Add-Paragraph $doc 'Look at [a], [b] and [c].'
    Add-Caption $doc 'Figure' 'First'
    Add-Paragraph $doc 'Anchor paragraph.'
    Add-Caption $doc 'Figure' 'Second'
    Add-Caption $doc 'Figure' 'Third'
    Set-Reference $doc '[a]' 'Figure' 3 1
    Set-Reference $doc '[b]' 'Figure' 3 2
    Set-Reference $doc '[c]' 'Figure' 3 3
    $anchor = $doc.Content; $null = $anchor.Find.Execute('Anchor paragraph')
    $box = $doc.Shapes.AddTextbox(1, 100, 300, 200, 60, [ref]$anchor)
    Write-Caption $doc $box.TextFrame.TextRange 'Figure' 'In a box'
    $doc.Bookmarks.ShowHidden = $true
    $names = @($doc.Bookmarks | Sort-Object Start | ForEach-Object Name)
    $doc.Bookmarks.Item($names[2]).Range.InsertBefore('Swallowed text. ')
    $third = $doc.Bookmarks.Item($names[2]).Range
    $null = $doc.Bookmarks.Add($names[2], $doc.Range($third.Start - 16, $third.End))
    $null = $doc.Bookmarks.Add($names[1], $doc.Range($doc.Bookmarks.Item($names[1]).Start, $doc.Bookmarks.Item($names[1]).Start))
    Save-Fixture $doc 'oddities'
}
catch {
    Write-Output "$_ $($_.InvocationInfo.PositionMessage)"
    exit 1
}
finally {
    $word.Quit([ref]0)
}
