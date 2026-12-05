function ConvertFrom-MtWordHtml {
    <#
    .SYNOPSIS
        Turns a fragment of HTML into Word paragraphs.

    .DESCRIPTION
        Microsoft writes some texts as HTML, such as the remediation steps of a Secure Score improvement
        action. This keeps what a reader needs: the text, the list items as bullets and the links. All other
        markup is dropped. Text without markup comes back as one paragraph per line.

    .PARAMETER Html
        The HTML or plain text.

    .PARAMETER Relationship
        The list of relationship elements of the document. The relationship of each link is added to it.

    .PARAMETER Size
        Font size in half-points. Zero keeps the size of the paragraph style.

    .EXAMPLE
        $relationships = [System.Collections.Generic.List[string]]::new()
        ConvertFrom-MtWordHtml -Html '<ol><li>Open the portal.</li><li>Turn it on.</li></ol>' -Relationship $relationships

        Returns two bulleted paragraphs.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        [AllowEmptyString()]
        [string] $Html,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]] $Relationship,

        [int] $Size = 0
    )

    if ([string]::IsNullOrWhiteSpace($Html)) { return '' }

    # Set the links aside as markers, so their addresses survive the removal of the markup.
    $links = [System.Collections.Generic.List[object]]::new()
    $open = [string][char]0xE000
    $close = [string][char]0xE001
    $text = [regex]::Replace($Html, '(?is)<a\b[^>]*?href\s*=\s*["'']([^"'']*)["''][^>]*>(.*?)</a>', {
            param($match)
            $label = [System.Net.WebUtility]::HtmlDecode(($match.Groups[2].Value -replace '(?s)<[^>]+>', '')).Trim()
            $address = [System.Net.WebUtility]::HtmlDecode($match.Groups[1].Value).Trim()
            if (-not $label) { $label = $address }
            $links.Add([pscustomobject]@{ Url = $address; Text = $label })
            "$open$($links.Count - 1)$close"
        })

    $bullet = [string][char]0xE002
    $text = $text -replace '(?i)<li\b[^>]*>', "`n$bullet"
    $text = $text -replace '(?i)<br\s*/?>|</p>|</li>|</div>|</ol>|</ul>|</h[1-6]>|<p\b[^>]*>', "`n"
    $text = $text -replace '(?s)<[^>]+>', ''
    $text = [System.Net.WebUtility]::HtmlDecode($text)

    $xml = [System.Text.StringBuilder]::new()
    foreach ($line in ($text -split "`r?`n")) {
        $isBullet = $line.Contains($bullet)
        $content = ($line.Replace($bullet, '') -replace '\s+', ' ').Trim()
        if (-not $content) { continue }

        $runs = ''
        foreach ($part in [regex]::Split($content, "($open\d+$close)")) {
            if ($part -match "^$open(\d+)$close$") {
                $link = $links[[int]$Matches[1]]
                $runs += Get-MtWordLink -Url $link.Url -Text $link.Text -Relationship $Relationship -Size $Size
            } elseif ($part) {
                $runs += Get-MtWordRun -Text $part -Size $Size
            }
        }
        if ($runs) { [void]$xml.Append((Get-MtWordParagraph -Runs $runs -Bullet:$isBullet)) }
    }
    return $xml.ToString()
}
