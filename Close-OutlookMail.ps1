<#
.SYNOPSIS
    Close the open Outlook window of a received or sent mail, found by sender or subject text.
.DESCRIPTION
    Never touches drafts or windows with unsaved changes. If several open mails match, it
    closes none and lists them. Read/unread is not changed.
.EXAMPLE
    .\Close-OutlookMail.ps1 -Match 'Jira'
.EXAMPLE
    .\Close-OutlookMail.ps1 -Front
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low', DefaultParameterSetName = 'Match')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Match')]
    [string]$Match,

    [Parameter(Mandatory, ParameterSetName = 'Front')]
    [switch]$Front
)
Import-Module (Join-Path $PSScriptRoot 'OutlookTools.psm1')
$outlook = OutlookTools\Connect-Outlook
$rx = if ($Front) { '' } else { [regex]::Escape($Match) }
$label = if ($Front) { 'the front window' } else { "'$Match'" }

$windows = if ($Front) { $outlook.ActiveInspector() } else { $outlook.Inspectors }
$found = @(foreach ($inspector in $windows) {
    $item = $inspector.CurrentItem
    if ($item.Class -ne 43 -or -not $item.Sent) { continue } # 43 = olMail; not Sent = draft
    if ("$($item.SenderName) $($item.Subject)" -notmatch $rx) { continue }
    [PSCustomObject]@{ Inspector = $inspector; Item = $item }
})

if (-not $found.Count) { throw "No open mail window matches $label." }
if ($found.Count -gt 1) {
    throw "Several open mails match $label, none closed: $(($found | ForEach-Object { "'$($_.Item.Subject)'" }) -join ', ')"
}

$item = $found[0].Item
if (-not $item.Saved) { throw "'$($item.Subject)' has unsaved changes, so it was left open." }

$result = [PSCustomObject]@{
    Status  = 'NotClosed'
    Subject = $item.Subject
    From    = $item.SenderName
    UnRead  = $item.UnRead
    EntryID = $item.EntryID
}
if ($PSCmdlet.ShouldProcess("$($item.SenderName) | $($item.Subject)", 'Close window')) {
    $found[0].Inspector.Close(1) # olDiscard: nothing unsaved at this point, avoids a prompt
    $result.Status = 'Closed'
}
$result
