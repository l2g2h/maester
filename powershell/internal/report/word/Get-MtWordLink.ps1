function Get-MtWordLink {
    <#
    .SYNOPSIS
        Returns the WordprocessingML for a hyperlink and records its relationship.

    .DESCRIPTION
        A hyperlink in a Word document points at a relationship of the document part. This adds that
        relationship to the list it is given and returns the run that shows the link.

        A tenant ID in the address (the tid parameter Microsoft adds to portal links) is removed, so that a
        document passed on to others does not carry it. The portal picks the tenant from the reader's sign-in.

        An address that is not http or https is returned as plain text, not as a link.

    .PARAMETER Url
        The address the link opens.

    .PARAMETER Text
        The text shown for the link.

    .PARAMETER Relationship
        The list of relationship elements of the document. The link's relationship is added to it.

    .PARAMETER Size
        Font size in half-points. Zero keeps the size of the paragraph style.

    .EXAMPLE
        $relationships = [System.Collections.Generic.List[string]]::new()
        Get-MtWordLink -Url 'https://security.microsoft.com/securescore' -Text 'Open' -Relationship $relationships

        Returns the run for a link with the text Open and adds its relationship to $relationships.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string] $Url,

        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string] $Text,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]] $Relationship,

        [int] $Size = 0
    )

    if ($Url -notmatch '^https?://') { return Get-MtWordRun -Text $Text -Size $Size }

    # Drop the tenant ID parameter, then tidy the separators it leaves behind.
    $address = [regex]::Replace($Url, '(?i)(?<=[?&])tid=[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}&?', '')
    $address = $address -replace '[?&]$', ''

    $id = "rIdLink$($Relationship.Count + 1)"
    $Relationship.Add("<Relationship Id=`"$id`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink`" Target=`"$(ConvertTo-MtWordText $address)`" TargetMode=`"External`"/>")
    $sizeXml = if ($Size -gt 0) { "<w:sz w:val=`"$Size`"/><w:szCs w:val=`"$Size`"/>" } else { '' }
    return "<w:hyperlink r:id=`"$id`" w:history=`"1`"><w:r><w:rPr><w:rStyle w:val=`"Hyperlink`"/>$sizeXml</w:rPr><w:t xml:space=`"preserve`">$(ConvertTo-MtWordText $Text)</w:t></w:r></w:hyperlink>"
}
