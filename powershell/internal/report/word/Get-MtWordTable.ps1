function Get-MtWordTable {
    <#
    .SYNOPSIS
        Returns the WordprocessingML for a table.

    .DESCRIPTION
        Builds a table with a shaded header row that repeats on every page and rows that do not split across
        pages. A cell is given as paragraph XML; plain text is wrapped in a paragraph.

    .PARAMETER Header
        The column titles. Leave empty for a table without a header row.

    .PARAMETER Row
        The rows, each an array with one entry per column: paragraph XML, or plain text.

    .PARAMETER Width
        The width of each column in twentieths of a point (1440 is one inch).

    .PARAMETER HeaderFill
        Fill colour of the header row as six hexadecimal digits.

    .PARAMETER FirstColumnFill
        Fill colour for the first column, for a table that lists labels and values.

    .EXAMPLE
        Get-MtWordTable -Header 'Measure', 'Score' -Row @(, @('Your organization', '37%')) -Width 5000, 4360

        Returns a table with one row.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [string[]] $Header = @(),

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]] $Row,

        [Parameter(Mandatory)]
        [int[]] $Width,

        [string] $HeaderFill = '1F3864',

        [string] $FirstColumnFill = ''
    )

    $cell = {
        param([string] $Content, [int] $CellWidth, [string] $Fill)
        $shade = if ($Fill) { "<w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$Fill`"/>" } else { '' }
        if (-not $Content) { $Content = '<w:p/>' }
        elseif ($Content -notmatch '^\s*<w:(p|tbl)[ >/]') { $Content = Get-MtWordParagraph -Runs (Get-MtWordRun -Text $Content -Size 19) }
        "<w:tc><w:tcPr><w:tcW w:w=`"$CellWidth`" w:type=`"dxa`"/>$shade</w:tcPr>$Content</w:tc>"
    }

    $border = 'w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"'
    $borders = "<w:tblBorders><w:top $border/><w:left $border/><w:bottom $border/><w:right $border/><w:insideH $border/><w:insideV $border/></w:tblBorders>"
    $margins = '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>'
    $grid = ($Width | ForEach-Object { "<w:gridCol w:w=`"$_`"/>" }) -join ''
    $total = ($Width | Measure-Object -Sum).Sum

    $xml = [System.Text.StringBuilder]::new()
    [void]$xml.Append("<w:tbl><w:tblPr><w:tblW w:w=`"$total`" w:type=`"dxa`"/>$borders<w:tblLayout w:type=`"fixed`"/>$margins</w:tblPr><w:tblGrid>$grid</w:tblGrid>")

    if ($Header.Count -gt 0) {
        $cells = for ($i = 0; $i -lt $Width.Count; $i++) {
            $title = if ($i -lt $Header.Count) { $Header[$i] } else { '' }
            & $cell (Get-MtWordParagraph -Runs (Get-MtWordRun -Text $title -Bold -Color 'FFFFFF' -Size 19)) $Width[$i] $HeaderFill
        }
        [void]$xml.Append("<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>$($cells -join '')</w:tr>")
    }

    foreach ($entry in $Row) {
        $values = @($entry)
        $cells = for ($i = 0; $i -lt $Width.Count; $i++) {
            $value = if ($i -lt $values.Count) { [string]$values[$i] } else { '' }
            $fill = if ($i -eq 0) { $FirstColumnFill } else { '' }
            & $cell $value $Width[$i] $fill
        }
        [void]$xml.Append("<w:tr><w:trPr><w:cantSplit/></w:trPr>$($cells -join '')</w:tr>")
    }

    # Word needs a paragraph after a table.
    [void]$xml.Append('</w:tbl><w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>')
    return $xml.ToString()
}
