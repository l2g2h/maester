function Get-MtWordParagraph {
    <#
    .SYNOPSIS
        Returns the WordprocessingML for one paragraph.

    .DESCRIPTION
        Builds a paragraph from plain text or from runs that are already built, with an optional style,
        a bullet, centred alignment or a page break after it.

    .PARAMETER Text
        Plain text for a paragraph with one run. Ignored when Runs is given.

    .PARAMETER Runs
        Run XML from Get-MtWordRun or Get-MtWordLink.

    .PARAMETER Style
        The paragraph style: Title, Subtitle, Heading1, Heading2, Heading3 or Note.

    .PARAMETER Bullet
        Starts the paragraph with a bullet and indents it.

    .PARAMETER Center
        Centres the paragraph.

    .PARAMETER KeepNext
        Keeps the paragraph on the same page as the one after it.

    .PARAMETER PageBreak
        Returns a paragraph that only holds a page break.

    .EXAMPLE
        Get-MtWordParagraph -Text 'At a glance' -Style Heading1

        Returns a first-level heading.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Position = 0)]
        [AllowEmptyString()]
        [string] $Text = '',

        [string] $Runs = '',

        [ValidateSet('', 'Title', 'Subtitle', 'Heading1', 'Heading2', 'Heading3', 'Note')]
        [string] $Style = '',

        [switch] $Bullet,

        [switch] $Center,

        [switch] $KeepNext,

        [switch] $PageBreak
    )

    if ($PageBreak) { return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' }

    $properties = ''
    if ($Style) { $properties += "<w:pStyle w:val=`"$Style`"/>" }
    if ($KeepNext) { $properties += '<w:keepNext/>' }
    if ($Bullet) { $properties += '<w:spacing w:after="60"/><w:ind w:left="360" w:hanging="240"/>' }
    if ($Center) { $properties += '<w:jc w:val="center"/>' }
    if ($properties) { $properties = "<w:pPr>$properties</w:pPr>" }

    $body = if ($Runs) { $Runs } else { Get-MtWordRun -Text $Text }
    if ($Bullet) { $body = (Get-MtWordRun -Text ([string][char]0x2022 + ' ')) + $body }
    return "<w:p>$properties$body</w:p>"
}
