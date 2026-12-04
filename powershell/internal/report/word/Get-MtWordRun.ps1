function Get-MtWordRun {
    <#
    .SYNOPSIS
        Returns the WordprocessingML for one run of text.

    .DESCRIPTION
        A run is a stretch of text with one formatting. Paragraphs, table cells and links are built from runs.

    .PARAMETER Text
        The text of the run.

    .PARAMETER Bold
        Makes the text bold.

    .PARAMETER Italic
        Makes the text italic.

    .PARAMETER Color
        Text colour as six hexadecimal digits, for example C62828.

    .PARAMETER Size
        Font size in half-points: 21 is 10.5 pt. Zero keeps the size of the paragraph style.

    .EXAMPLE
        Get-MtWordRun -Text 'Completed' -Bold

        Returns a bold run with the text Completed.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Position = 0)]
        [AllowEmptyString()]
        [string] $Text = '',

        [switch] $Bold,

        [switch] $Italic,

        [string] $Color = '',

        [int] $Size = 0
    )

    $properties = ''
    if ($Bold) { $properties += '<w:b/>' }
    if ($Italic) { $properties += '<w:i/>' }
    if ($Color -match '^[0-9A-Fa-f]{6}$') { $properties += "<w:color w:val=`"$Color`"/>" }
    if ($Size -gt 0) { $properties += "<w:sz w:val=`"$Size`"/><w:szCs w:val=`"$Size`"/>" }
    if ($properties) { $properties = "<w:rPr>$properties</w:rPr>" }
    return "<w:r>$properties<w:t xml:space=`"preserve`">$(ConvertTo-MtWordText $Text)</w:t></w:r>"
}
