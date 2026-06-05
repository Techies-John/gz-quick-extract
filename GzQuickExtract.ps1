#Requires -Version 5.1
<#
.SYNOPSIS
    Extract .gz files from Explorer with Ctrl+3.

.DESCRIPTION
    Select one or more .gz files (or a folder) in File Explorer, press Ctrl+3,
    and each .gz is decompressed beside the archive (file.csv.gz -> file.csv).

    Uses built-in .NET gzip — no 7-Zip required.
#>

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
public static class NativeHotKey {
    public const int WM_HOTKEY = 0x0312;
    public const uint MOD_CONTROL = 0x0002;
    [DllImport("user32.dll")]
    public static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);
    [DllImport("user32.dll")]
    public static extern bool UnregisterHotKey(IntPtr hWnd, int id);
    [DllImport("user32.dll")]
    public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll", CharSet = CharSet.Auto)]
    public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);
}
public class HotKeyForm : Form {
    public const int WM_HOTKEY = 0x0312;
    public int HotKeyId;
    public Action OnHotKey;
    protected override void WndProc(ref Message m) {
        if (m.Msg == WM_HOTKEY && m.WParam.ToInt32() == HotKeyId) {
            if (OnHotKey != null) { OnHotKey.Invoke(); }
            return;
        }
        base.WndProc(ref m);
    }
}
"@ -ReferencedAssemblies System.Windows.Forms

$HotKeyId = 9031
$script:LastActionAt = [datetime]::MinValue

function Show-Balloon {
    param(
        [string]$Title,
        [string]$Text,
        [System.Windows.Forms.ToolTipIcon]$Icon = [System.Windows.Forms.ToolTipIcon]::Info
    )
    if ($script:NotifyIcon) {
        $script:NotifyIcon.BalloonTipTitle = $Title
        $script:NotifyIcon.BalloonTipText = $Text
        $script:NotifyIcon.BalloonTipIcon = $Icon
        $script:NotifyIcon.ShowBalloonTip(4000)
    }
}

function Get-ExplorerSelection {
    $hwnd = [NativeHotKey]::GetForegroundWindow()
    if ($hwnd -eq [IntPtr]::Zero) {
        return @()
    }

    $sb = New-Object System.Text.StringBuilder 256
    [NativeHotKey]::GetClassName($hwnd, $sb, $sb.Capacity) | Out-Null
    $winClass = $sb.ToString()

    if ($winClass -notmatch '^(Progman|WorkerW|(Cabinet|Explore)WClass)$') {
        return @()
    }

    $shell = New-Object -ComObject Shell.Application
    $paths = New-Object System.Collections.Generic.List[string]
    $shellFolderView = $null

    if ($winClass -match 'Progman|WorkerW') {
        $shellFolderView = $shell.Windows().Item(8).Document
    } else {
        foreach ($window in @($shell.Windows())) {
            try {
                if ([int64]$window.HWND -eq $hwnd.ToInt64()) {
                    $shellFolderView = $window.Document
                    break
                }
            } catch {
                continue
            }
        }
    }

    if (-not $shellFolderView) {
        return @()
    }

    foreach ($item in @($shellFolderView.SelectedItems())) {
        if ($item.Path) {
            [void]$paths.Add([string]$item.Path)
        }
    }

    if ($paths.Count -eq 0) {
        try {
            $current = [string]$shellFolderView.Folder.Self.Path
            if ($current) {
                [void]$paths.Add($current)
            }
        } catch {
        }
    }

    return $paths.ToArray()
}

function Get-GzTargets {
    param([string[]]$SelectedPaths)

    $targets = New-Object System.Collections.Generic.List[string]

    foreach ($path in $SelectedPaths) {
        if (-not $path) { continue }

        if (Test-Path -LiteralPath $path -PathType Leaf) {
            if ($path -match '\.gz$') {
                [void]$targets.Add($path)
            }
            continue
        }

        if (Test-Path -LiteralPath $path -PathType Container) {
            Get-ChildItem -LiteralPath $path -File -Filter '*.gz' | ForEach-Object {
                [void]$targets.Add($_.FullName)
            }
        }
    }

    return ($targets | Select-Object -Unique)
}

function Expand-GzFile {
    param([string]$GzPath)

    $outPath = $GzPath -replace '\.gz$',''

    $inStream = [System.IO.File]::OpenRead($GzPath)
    try {
        $gzip = New-Object System.IO.Compression.GZipStream(
            $inStream,
            [System.IO.Compression.CompressionMode]::Decompress
        )
        try {
            $outStream = [System.IO.File]::Create($outPath)
            try {
                $gzip.CopyTo($outStream)
            } finally {
                $outStream.Dispose()
            }
        } finally {
            $gzip.Dispose()
        }
    } finally {
        $inStream.Dispose()
    }

    return $outPath
}

function Invoke-GzExtract {
    if (((Get-Date) - $script:LastActionAt).TotalMilliseconds -lt 400) {
        return
    }
    $script:LastActionAt = Get-Date

    try {
        $selected = Get-ExplorerSelection
        if (-not $selected -or $selected.Count -eq 0) {
            Show-Balloon 'GZ Extract' 'Open File Explorer, select .gz file(s) or a folder, then press Ctrl+3.' ([System.Windows.Forms.ToolTipIcon]::Warning)
            return
        }

        $gzFiles = Get-GzTargets -SelectedPaths $selected
        if ($gzFiles.Count -eq 0) {
            Show-Balloon 'GZ Extract' 'No .gz files found in your selection.' ([System.Windows.Forms.ToolTipIcon]::Warning)
            return
        }

        $extracted = New-Object System.Collections.Generic.List[string]
        $failed = New-Object System.Collections.Generic.List[string]

        foreach ($gz in $gzFiles) {
            try {
                $out = Expand-GzFile -GzPath $gz
                [void]$extracted.Add([System.IO.Path]::GetFileName($out))
            } catch {
                [void]$failed.Add([System.IO.Path]::GetFileName($gz))
            }
        }

        if ($extracted.Count -gt 0 -and $failed.Count -eq 0) {
            $names = ($extracted | Select-Object -First 3) -join ', '
            if ($extracted.Count -gt 3) { $names += " (+$($extracted.Count - 3) more)" }
            Show-Balloon 'GZ Extract' "Extracted: $names"
        } elseif ($extracted.Count -gt 0) {
            Show-Balloon 'GZ Extract' "Extracted $($extracted.Count); failed: $($failed.Count)." ([System.Windows.Forms.ToolTipIcon]::Warning)
        } else {
            Show-Balloon 'GZ Extract' 'Extraction failed.' ([System.Windows.Forms.ToolTipIcon]::Error)
        }
    } catch {
        Show-Balloon 'GZ Extract' $_.Exception.Message ([System.Windows.Forms.ToolTipIcon]::Error)
    }
}

$script:NotifyIcon = New-Object System.Windows.Forms.NotifyIcon
$script:NotifyIcon.Icon = [System.Drawing.SystemIcons]::Application
$script:NotifyIcon.Text = 'GZ Quick Extract (Ctrl+3)'
$script:NotifyIcon.Visible = $true

$menu = New-Object System.Windows.Forms.ContextMenuStrip
$extractItem = $menu.Items.Add('Extract now (Ctrl+3)')
$null = $menu.Items.Add('-')
$startupItem = $menu.Items.Add('Add to Windows startup')
$exitItem = $menu.Items.Add('Exit')

$extractItem.Add_Click({ Invoke-GzExtract })
$startupItem.Add_Click({
    $startup = [Environment]::GetFolderPath('Startup')
    $vbs = Join-Path $PSScriptRoot 'Start-Hidden.vbs'
    $shortcut = Join-Path $startup 'GZ Quick Extract.lnk'
    $wsh = New-Object -ComObject WScript.Shell
    $link = $wsh.CreateShortcut($shortcut)
    $link.TargetPath = $vbs
    $link.WorkingDirectory = $PSScriptRoot
    $link.Description = 'Extract .gz files with Ctrl+3 in Explorer'
    $link.Save()
    Show-Balloon 'GZ Quick Extract' 'Added to Windows startup.'
})
$exitItem.Add_Click({
    [NativeHotKey]::UnregisterHotKey($script:HotKeyForm.Handle, $HotKeyId) | Out-Null
    $script:NotifyIcon.Visible = $false
    $script:NotifyIcon.Dispose()
    $script:HotKeyForm.Close()
})

$script:NotifyIcon.ContextMenuStrip = $menu
$script:NotifyIcon.Add_DoubleClick({ Invoke-GzExtract })

$script:HotKeyForm = New-Object HotKeyForm
$script:HotKeyForm.Text = 'GZ Quick Extract'
$script:HotKeyForm.ShowInTaskbar = $false
$script:HotKeyForm.WindowState = [System.Windows.Forms.FormWindowState]::Minimized
$script:HotKeyForm.Opacity = 0
$script:HotKeyForm.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedToolWindow
$script:HotKeyForm.Width = 0
$script:HotKeyForm.Height = 0
$script:HotKeyForm.HotKeyId = $HotKeyId
$script:HotKeyForm.OnHotKey = { Invoke-GzExtract }

$script:HotKeyForm.Add_Load({
    $registered = [NativeHotKey]::RegisterHotKey(
        $script:HotKeyForm.Handle,
        $HotKeyId,
        [NativeHotKey]::MOD_CONTROL,
        0x33
    )
    if (-not $registered) {
        [System.Windows.Forms.MessageBox]::Show(
            'Could not register Ctrl+3. Another program may be using that hotkey.',
            'GZ Quick Extract',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
    } else {
        Show-Balloon 'GZ Quick Extract' 'Ready. Select .gz file(s) or folder in Explorer, press Ctrl+3.'
    }
})

$script:HotKeyForm.Add_FormClosing({
    [NativeHotKey]::UnregisterHotKey($script:HotKeyForm.Handle, $HotKeyId) | Out-Null
    if ($script:NotifyIcon) {
        $script:NotifyIcon.Visible = $false
        $script:NotifyIcon.Dispose()
    }
})

[void]$script:HotKeyForm.ShowDialog()
