function Get-MtSecureScoreSummary {
    <#
    .SYNOPSIS
        Returns the tenant's Microsoft Secure Score, its trend and its breakdown by category.

    .DESCRIPTION
        Reads the daily Microsoft Secure Score snapshots from Microsoft Graph and returns the figures the report
        shows beside Maester's own results: the latest score and its maximum, the score of each earlier day,
        the score per control category and the averages Microsoft publishes for comparison.

        This is opt-in. It reads only when the Microsoft Graph session already holds SecurityEvents.Read.All
        (or SecurityEvents.ReadWrite.All), a permission that is not among the default scopes of Connect-Maester.
        Without it the function returns nothing and makes no request.

        When the permission is held and the scores cannot be read, the returned object says why in Status and
        Reason, so that a report can show "not available" instead of a score of zero.

    .PARAMETER Days
        The number of daily snapshots to return, newest first as Microsoft Graph lists them. Microsoft keeps
        90 days.

    .EXAMPLE
        Get-MtSecureScoreSummary

        Returns the Secure Score summary with up to 90 days of history, or nothing when the session does not
        hold SecurityEvents.Read.All.

    .EXAMPLE
        Get-MtSecureScoreSummary -Days 30

        Returns the summary with the last 30 daily snapshots.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $false)]
        [ValidateRange(1, 90)]
        [int] $Days = 90
    )

    if (-not (Test-MtConnection Graph)) { return }

    $context = Get-MgContext
    $held = @(if ($context) { $context.Scopes })
    $accepted = @('SecurityEvents.Read.All', 'SecurityEvents.ReadWrite.All')
    if (-not @($held | Where-Object { $_ -in $accepted })) {
        Write-Verbose 'Microsoft Secure Score is not read: the Microsoft Graph session does not hold SecurityEvents.Read.All.'
        return
    }

    try {
        # One page only. Microsoft Graph lists the snapshots newest first, so $top is the number of days.
        $response = Invoke-MtGraphRequest -RelativeUri 'security/secureScores' -QueryParameters @{ '$top' = $Days } -DisablePaging
    } catch {
        $status = if ($_.Exception.Message -match '(?i)403|forbidden|authorization') { 'NotAuthorized' } else { 'Error' }
        return [pscustomobject]@{ Status = $status; Reason = $_.Exception.Message }
    }

    $snapshots = @(@($response.value) | Where-Object { $_ })
    if ($snapshots.Count -eq 0) {
        return [pscustomobject]@{ Status = 'NoData'; Reason = 'Microsoft Graph returned no Secure Score snapshot for this tenant.' }
    }

    $toPercent = {
        param($Score, $Max)
        if ($null -eq $Max -or [double]$Max -le 0) { return $null }
        return [math]::Round(([double]$Score / [double]$Max) * 100, 2)
    }
    $toDate = {
        param($Value)
        if ($Value -is [datetime]) { return $Value.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') }
        if ($Value -is [datetimeoffset]) { return $Value.UtcDateTime.ToString('yyyy-MM-ddTHH:mm:ssZ') }
        return [string]$Value
    }

    $latest = $snapshots[0]

    # Oldest first, the order a trend is drawn in.
    $trend = @(for ($i = $snapshots.Count - 1; $i -ge 0; $i--) {
            $day = $snapshots[$i]
            [pscustomobject]@{
                Date         = & $toDate $day.createdDateTime
                CurrentScore = [math]::Round([double]$day.currentScore, 2)
                MaxScore     = [math]::Round([double]$day.maxScore, 2)
                Percentage   = & $toPercent $day.currentScore $day.maxScore
            }
        })

    # The maximum of each control comes from its profile. The snapshot holds only the points attained.
    # Same request as the Secure Score improvement actions check makes, so it is served from the session cache
    # when that check has run. If it fails, the categories carry no maximum.
    $maxByControl = @{}
    try {
        foreach ($controlProfile in @(Invoke-MtGraphRequest -RelativeUri 'security/secureScoreControlProfiles')) {
            if ($controlProfile -and $controlProfile.id) { $maxByControl[[string]$controlProfile.id] = $controlProfile.maxScore }
        }
    } catch {
        Write-Verbose "Secure Score control profiles could not be read: $($_.Exception.Message)"
    }

    $categories = @(@($latest.controlScores) | Where-Object { $_ } |
            Group-Object -Property { if ($_.controlCategory) { [string]$_.controlCategory } else { 'Other' } } |
            Sort-Object -Property Name |
            ForEach-Object {
                $score = 0.0
                $max = 0.0
                $known = 0
                foreach ($control in $_.Group) {
                    $score += [double]$control.score
                    $name = [string]$control.controlName
                    if ($maxByControl.ContainsKey($name) -and $null -ne $maxByControl[$name]) {
                        $max += [double]$maxByControl[$name]
                        $known++
                    }
                }
                # A maximum is given only when every control of the category has one; a partial sum would
                # overstate the percentage.
                $hasMax = $known -eq $_.Group.Count -and $max -gt 0
                [pscustomobject]@{
                    Category     = $_.Name
                    Controls     = $_.Group.Count
                    CurrentScore = [math]::Round($score, 2)
                    MaxScore     = if ($hasMax) { [math]::Round($max, 2) } else { $null }
                    Percentage   = if ($hasMax) { & $toPercent $score $max } else { $null }
                }
            })

    # The averages Microsoft publishes with the latest snapshot, as Microsoft Graph returns them.
    $comparative = @(@($latest.averageComparativeScores) | Where-Object { $_ -and $_.basis } | ForEach-Object {
            [pscustomobject]@{
                Basis        = [string]$_.basis
                AverageScore = if ($null -ne $_.averageScore) { [math]::Round([double]$_.averageScore, 2) } else { $null }
            }
        })

    return [pscustomobject]@{
        Status       = 'Available'
        Reason       = $null
        CreatedAt    = & $toDate $latest.createdDateTime
        CurrentScore = [math]::Round([double]$latest.currentScore, 2)
        MaxScore     = [math]::Round([double]$latest.maxScore, 2)
        Percentage   = & $toPercent $latest.currentScore $latest.maxScore
        Comparative  = $comparative
        Categories   = $categories
        Trend        = $trend
    }
}
