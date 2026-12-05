function Get-MtWordImageSize {
    <#
    .SYNOPSIS
        Returns the width and height in pixels of a PNG or JPEG image.

    .DESCRIPTION
        Reads the size from the file header, without System.Drawing, so it works on every platform. An image
        that is neither PNG nor JPEG gives a width and height of zero.

    .PARAMETER Bytes
        The content of the image file.

    .EXAMPLE
        Get-MtWordImageSize -Bytes ([System.IO.File]::ReadAllBytes('./cover.png'))

        Returns an object with Width, Height and Extension.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [byte[]] $Bytes
    )

    if ($Bytes.Length -gt 24 -and $Bytes[0] -eq 0x89 -and $Bytes[1] -eq 0x50 -and $Bytes[2] -eq 0x4E -and $Bytes[3] -eq 0x47) {
        $width = ([int]$Bytes[16] -shl 24) -bor ([int]$Bytes[17] -shl 16) -bor ([int]$Bytes[18] -shl 8) -bor [int]$Bytes[19]
        $height = ([int]$Bytes[20] -shl 24) -bor ([int]$Bytes[21] -shl 16) -bor ([int]$Bytes[22] -shl 8) -bor [int]$Bytes[23]
        return [pscustomobject]@{ Width = $width; Height = $height; Extension = 'png' }
    }

    if ($Bytes.Length -gt 4 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xD8) {
        $i = 2
        while ($i + 9 -lt $Bytes.Length) {
            if ($Bytes[$i] -ne 0xFF) { $i++; continue }
            $marker = $Bytes[$i + 1]
            # A start-of-frame marker holds the size. C4, C8 and CC are not frames.
            if ($marker -ge 0xC0 -and $marker -le 0xCF -and $marker -notin 0xC4, 0xC8, 0xCC) {
                $height = ([int]$Bytes[$i + 5] -shl 8) -bor [int]$Bytes[$i + 6]
                $width = ([int]$Bytes[$i + 7] -shl 8) -bor [int]$Bytes[$i + 8]
                return [pscustomobject]@{ Width = $width; Height = $height; Extension = 'jpeg' }
            }
            $length = ([int]$Bytes[$i + 2] -shl 8) -bor [int]$Bytes[$i + 3]
            if ($length -lt 2) { break }
            $i += 2 + $length
        }
    }

    return [pscustomobject]@{ Width = 0; Height = 0; Extension = '' }
}
