<#
.SYNOPSIS
    Open an existing mail (received or sent) in its own Outlook window, maximized and on top.
.DESCRIPTION
    Standalone: uses OutlookTools.psm1 only to connect and find mail, and changes nothing in it.
    Outlook marks a mail read when it opens. The script puts an unread mail back to unread,
    so opening never changes the state; -MarkRead leaves it read.
.EXAMPLE
    Get-OutlookMail -From 'Jira' -Count 1 | .\Open-OutlookMail.ps1
.EXAMPLE
    Get-OutlookMail -FolderPath 'Sent Items' -Subject 'Report' -Count 1 | .\Open-OutlookMail.ps1
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
param(
    [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
    [string]$EntryID,

    [switch]$MarkRead,

    [switch]$NormalWindow
)
begin {
    Import-Module (Join-Path $PSScriptRoot 'OutlookTools.psm1')
    $namespace = (OutlookTools\Connect-Outlook).GetNamespace('MAPI')

    # Windows blocks SetForegroundWindow from a background process, so the window is also
    # raised through the topmost band; that puts it on top even when focus is refused.
    if (-not ('OutlookTools.WindowRaiser' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace OutlookTools {
    [ComImport, Guid("00000114-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleWindow {
        void GetWindow(out IntPtr hwnd);
        void ContextSensitiveHelp(bool enterMode);
    }
    public static class WindowRaiser {
        [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
        public static bool Raise(object inspector) {
            IntPtr h;
            ((IOleWindow)inspector).GetWindow(out h);
            const uint noMoveNoSizeShow = 0x0001 | 0x0002 | 0x0040;
            bool top = SetWindowPos(h, new IntPtr(-1), 0, 0, 0, 0, noMoveNoSizeShow);
            bool normal = SetWindowPos(h, new IntPtr(-2), 0, 0, 0, 0, noMoveNoSizeShow);
            SetForegroundWindow(h);
            return top && normal;
        }
    }
}
'@
    }
}
process {
    $item = $namespace.GetItemFromID($EntryID)
    if (-not $item) { throw "Mail item not found." }

    $status = 'NotOpened'
    if ($PSCmdlet.ShouldProcess("$($item.SenderName) | $($item.Subject)", 'Open in Outlook')) {
        $keepUnread = $item.UnRead -and -not $MarkRead
        $item.Display($false)
        $inspector = $item.GetInspector
        $inspector.WindowState = if ($NormalWindow) { 2 } else { 0 } # olNormalWindow / olMaximized
        $inspector.Activate()
        $status = 'Opened'
        try {
            if (-not [OutlookTools.WindowRaiser]::Raise($inspector)) { Write-Warning 'The mail is open but may be behind other windows.' }
        }
        catch { Write-Warning "The mail is open but may be behind other windows: $($_.Exception.Message)" }

        try {
            Start-Sleep -Milliseconds 500 # let Outlook finish marking it read first
            if ($item.UnRead -ne $keepUnread) {
                $item.UnRead = $keepUnread
                $item.Save()
            }
        }
        catch { Write-Warning "The mail is open, but its read/unread state could not be set: $($_.Exception.Message)" }
    }

    [PSCustomObject]@{
        Status  = $status
        Subject = $item.Subject
        From    = $item.SenderName
        To      = $item.To
        Date    = $item.ReceivedTime
        UnRead  = $item.UnRead
        EntryID = $item.EntryID
    }
}
