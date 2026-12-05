function Export-MtWordReport {
    <#
    .SYNOPSIS
        Writes Word reports of the Microsoft Secure Score from the results of a Maester run.

    .DESCRIPTION
        Reads the Microsoft Secure Score that a Maester run added to its results and writes it as Word
        documents (.docx), one per audience:

        Executive       The score, the comparison with similar organizations, the score per category, the
                        candidate projects by product area and the actions worth the most. No remediation
                        steps and no links.
        Technical       Every scored action by product area, with its status, points, Microsoft's current-state
                        text and a link to where it is changed.
        Implementation  Per open action Microsoft's remediation steps, its ratings for user impact and
                        implementation cost, a link, and empty fields for an owner, a date and notes.

        Without -Audience all three are written. No installation of Word is needed.

        The run must have included the score: add "MicrosoftScores": [ "SecureScore" ] to GlobalSettings in
        maester-config.json and sign in with SecurityEvents.Read.All before Invoke-Maester.

        The name on the cover, the cover picture and the heading colour come from a branding file, from the
        parameters, or both; a parameter wins over the file. With neither, the cover has no picture and no
        name. The branding file is JSON:

            {
              "PreparedBy": "Contoso Consulting",
              "CoverImage": "cover.png",
              "CoverImageWidthInches": 6.5,
              "AccentColor": "1F3864"
            }

        A relative CoverImage is read from the folder of the branding file. Keep the branding file outside
        any shared repository.

        Links to Microsoft's portals are written without the tenant ID, so a document passed on to others
        does not carry it.

    .PARAMETER Path
        The JSON results file of a Maester run, for example ./test-results/TestResults-2026-01-15-093000.json.

    .PARAMETER MaesterResults
        The results object of a Maester run, as Invoke-Maester -PassThru or Import-MtMaesterResult returns it.

    .PARAMETER OutputFolder
        The folder the documents are written to. By default the folder of the results file, or the current
        folder when the results are passed as an object.

    .PARAMETER Audience
        Which documents to write: Executive, Technical, Implementation. By default all three.

    .PARAMETER BrandingFile
        A JSON file with PreparedBy, CoverImage, CoverImageWidthInches and AccentColor.

    .PARAMETER PreparedBy
        Who prepared the report, shown on the cover. Overrides the branding file.

    .PARAMETER PreparedFor
        The organization the report is for, shown on the cover. By default the tenant name in the results.

    .PARAMETER CoverImage
        A PNG or JPEG picture for the cover. Overrides the branding file.

    .PARAMETER AccentColor
        Colour of the title and the headings as six hexadecimal digits, for example 1F3864. Overrides the
        branding file.

    .EXAMPLE
        Export-MtWordReport -Path ./test-results/TestResults-2026-01-15-093000.json

        Writes the executive summary, the technical action list and the implementation plan next to the
        results file.

    .EXAMPLE
        Export-MtWordReport -Path ./results.json -Audience Executive -PreparedBy 'Contoso Consulting' -PreparedFor 'Fabrikam'

        Writes only the executive summary, with both names on the cover.

    .EXAMPLE
        Invoke-Maester -PassThru | Export-MtWordReport -OutputFolder ./reports -BrandingFile ~/maester-branding.json

        Runs Maester and writes the three documents to ./reports with the cover picture and name from the
        branding file.

    .LINK
        https://maester.dev/docs/commands/Export-MtWordReport
    #>
    [CmdletBinding(DefaultParameterSetName = 'Path')]
    [OutputType([System.IO.FileInfo])]
    param(
        [Parameter(Mandatory, Position = 0, ParameterSetName = 'Path')]
        [Alias('FullName')]
        [string] $Path,

        [Parameter(Mandatory, ValueFromPipeline, ParameterSetName = 'Results')]
        [psobject] $MaesterResults,

        [Parameter()]
        [string] $OutputFolder,

        [Parameter()]
        [ValidateSet('Executive', 'Technical', 'Implementation')]
        [string[]] $Audience = @('Executive', 'Technical', 'Implementation'),

        [Parameter()]
        [string] $BrandingFile,

        [Parameter()]
        [string] $PreparedBy,

        [Parameter()]
        [string] $PreparedFor,

        [Parameter()]
        [string] $CoverImage,

        [Parameter()]
        [string] $AccentColor
    )

    process {
        if ($PSCmdlet.ParameterSetName -eq 'Path') {
            if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "The results file was not found: $Path" }
            $resolvedPath = (Resolve-Path -LiteralPath $Path).ProviderPath
            Write-Verbose "Reading the results from $resolvedPath"
            $MaesterResults = Get-Content -LiteralPath $resolvedPath -Raw | ConvertFrom-Json
            if (-not $OutputFolder) { $OutputFolder = Split-Path -Path $resolvedPath -Parent }
        }
        if (-not $OutputFolder) { $OutputFolder = (Get-Location).ProviderPath }

        $read = { param($InputObject, [string] $Name) if ($null -ne $InputObject -and $InputObject.PSObject.Properties[$Name]) { $InputObject.$Name } }

        $secureScore = & $read (& $read $MaesterResults 'MicrosoftScores') 'SecureScore'
        if (-not $secureScore) {
            throw 'These results hold no Microsoft Secure Score. Add "MicrosoftScores": [ "SecureScore" ] to GlobalSettings in maester-config.json, sign in with SecurityEvents.Read.All and run Invoke-Maester again.'
        }
        if ([string](& $read $secureScore 'Status') -ne 'Available') {
            throw "The Microsoft Secure Score could not be read in this run ($(& $read $secureScore 'Status')): $(& $read $secureScore 'Reason')"
        }

        # Branding: the file first, then the parameters over it.
        $branding = $null
        $brandingFolder = $null
        if ($BrandingFile) {
            if (-not (Test-Path -LiteralPath $BrandingFile -PathType Leaf)) { throw "The branding file was not found: $BrandingFile" }
            $brandingPath = (Resolve-Path -LiteralPath $BrandingFile).ProviderPath
            $brandingFolder = Split-Path -Path $brandingPath -Parent
            $branding = Get-Content -LiteralPath $brandingPath -Raw | ConvertFrom-Json
        }
        if (-not $PSBoundParameters.ContainsKey('PreparedBy')) { $PreparedBy = [string](& $read $branding 'PreparedBy') }
        if (-not $PSBoundParameters.ContainsKey('AccentColor')) { $AccentColor = [string](& $read $branding 'AccentColor') }
        if ($AccentColor -notmatch '^[0-9A-Fa-f]{6}$') { $AccentColor = '1F3864' }
        $imageWidth = 6.5
        $configuredWidth = & $read $branding 'CoverImageWidthInches'
        if ($configuredWidth -and [double]$configuredWidth -gt 0 -and [double]$configuredWidth -le 9) { $imageWidth = [double]$configuredWidth }

        $imagePath = $null
        if ($PSBoundParameters.ContainsKey('CoverImage')) {
            $imagePath = $CoverImage
        } elseif (& $read $branding 'CoverImage') {
            $imagePath = [string]$branding.CoverImage
            if (-not [System.IO.Path]::IsPathRooted($imagePath)) { $imagePath = Join-Path -Path $brandingFolder -ChildPath $imagePath }
        }
        $imageBytes = $null
        $imageSize = $null
        if ($imagePath) {
            if (-not (Test-Path -LiteralPath $imagePath -PathType Leaf)) { throw "The cover picture was not found: $imagePath" }
            $imageBytes = [System.IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $imagePath).ProviderPath)
            $imageSize = Get-MtWordImageSize -Bytes $imageBytes
            if ($imageSize.Width -le 0) {
                Write-Warning "The cover picture is not a PNG or JPEG and is left out: $imagePath"
                $imageBytes = $null
                $imageSize = $null
            }
        }

        if (-not $PSBoundParameters.ContainsKey('PreparedFor')) {
            $tenantName = [string](& $read $MaesterResults 'TenantName')
            $PreparedFor = if ($tenantName -and $tenantName -notmatch 'not connected') { $tenantName } else { '' }
        }

        $documents = [ordered]@{
            Executive      = @{ File = 'Secure Score - Executive summary.docx'; Footer = 'Microsoft Secure Score: executive summary'; Landscape = $false }
            Technical      = @{ File = 'Secure Score - Technical action list.docx'; Footer = 'Microsoft Secure Score: technical action list'; Landscape = $true }
            Implementation = @{ File = 'Secure Score - Implementation plan.docx'; Footer = 'Microsoft Secure Score: implementation plan'; Landscape = $false }
        }

        foreach ($name in $documents.Keys) {
            if ($name -notin $Audience) { continue }
            $relationships = [System.Collections.Generic.List[string]]::new()
            $body = Get-MtWordSecureScoreBody -SecureScore $secureScore -Audience $name -Relationship $relationships -PreparedBy $PreparedBy -PreparedFor $PreparedFor -CoverImageSize $imageSize -CoverImageWidthInches $imageWidth
            $target = Join-Path -Path $OutputFolder -ChildPath $documents[$name].File
            $written = Export-MtWordDocument -Path $target -Body $body -Relationship $relationships -CoverImage $imageBytes -CoverImageExtension $(if ($imageSize) { $imageSize.Extension } else { '' }) -AccentColor $AccentColor -FooterText $documents[$name].Footer -Landscape:$documents[$name].Landscape
            Write-Verbose "Wrote the $name document to $written"
            Get-Item -LiteralPath $written
        }
    }
}
