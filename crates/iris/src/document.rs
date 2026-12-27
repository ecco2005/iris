//! Windows document playback delegated to the installed WPS Office suite.
//!
//! PDF files are launched through KSO Launcher and monitored until their WPS PDF
//! window closes. PPT/PPTX files use WPS Presentation COM automation and remain
//! active until the slideshow window closes. The UI uses the generation token to
//! ignore stale completion callbacks when the user skips to another queue item.

use std::path::{Path, PathBuf};

#[derive(Default)]
pub(crate) struct DocumentState {
    path: Option<PathBuf>,
    generation: u64,
}

impl DocumentState {
    pub(crate) fn start(&mut self, path: PathBuf) -> u64 {
        self.generation = self.generation.wrapping_add(1);
        self.path = Some(path);
        self.generation
    }

    pub(crate) fn finish(&mut self, generation: u64) -> bool {
        if generation != self.generation || self.path.is_none() {
            return false;
        }
        self.path = None;
        true
    }

    pub(crate) fn clear(&mut self) -> Option<PathBuf> {
        self.generation = self.generation.wrapping_add(1);
        self.path.take()
    }

    pub(crate) fn is_active(&self) -> bool {
        self.path.is_some()
    }

    pub(crate) fn path(&self) -> Option<&Path> {
        self.path.as_deref()
    }

    pub(crate) fn generation(&self) -> u64 {
        self.generation
    }

    pub(crate) fn label(&self) -> Option<String> {
        self.path
            .as_deref()
            .and_then(Path::file_name)
            .map(|name| format!("正在由 WPS 播放：{}", name.to_string_lossy()))
    }
}

pub(crate) fn is_document_path(path: &Path) -> bool {
    cfg!(target_os = "windows")
        && path.extension().is_some_and(|ext| {
            ext.eq_ignore_ascii_case("pdf")
                || ext.eq_ignore_ascii_case("ppt")
                || ext.eq_ignore_ascii_case("pptx")
        })
}

pub(crate) fn is_pdf_path(path: &Path) -> bool {
    cfg!(target_os = "windows")
        && path.extension().is_some_and(|ext| ext.eq_ignore_ascii_case("pdf"))
}

pub(crate) fn is_presentation_path(path: &Path) -> bool {
    cfg!(target_os = "windows")
        && path.extension().is_some_and(|ext| {
            ext.eq_ignore_ascii_case("ppt") || ext.eq_ignore_ascii_case("pptx")
        })
}

#[cfg(target_os = "windows")]
pub(crate) fn play_with_wps_until_closed(path: &Path) -> Result<(), String> {
    use std::os::windows::process::CommandExt;
    use std::process::Command;

    let extension = path
        .extension()
        .and_then(|value| value.to_str())
        .unwrap_or_default();
    let script = if extension.eq_ignore_ascii_case("pdf") {
        PDF_SCRIPT
    } else if extension.eq_ignore_ascii_case("ppt") || extension.eq_ignore_ascii_case("pptx") {
        PRESENTATION_SCRIPT
    } else {
        return Err("不支持的文档格式".into());
    };

    let output = Command::new("powershell.exe")
        .args([
            "-NoLogo",
            "-NoProfile",
            "-NonInteractive",
            "-STA",
            "-WindowStyle",
            "Hidden",
            "-ExecutionPolicy",
            "Bypass",
            "-Command",
            script,
        ])
        // The file path is passed as an environment value, never interpolated
        // into PowerShell source or command-line script text.
        .env("IRIS_WPS_DOCUMENT", path)
        .creation_flags(0x0800_0000)
        .output()
        .map_err(|error| format!("无法启动 Windows PowerShell：{error}"))?;

    if output.status.success() {
        Ok(())
    } else {
        let detail = String::from_utf8_lossy(&output.stderr).trim().to_owned();
        Err(if detail.is_empty() {
            "WPS 无法打开此文档。请确认 64 位 WPS Office 已正确安装。".into()
        } else {
            format!("WPS 文档播放失败：{}", detail.chars().take(600).collect::<String>())
        })
    }
}

#[cfg(not(target_os = "windows"))]
pub(crate) fn play_with_wps_until_closed(_path: &Path) -> Result<(), String> {
    Err("当前平台不支持 WPS 文档播放".into())
}

/// Closes only the WPS window/document matching `path`. Used when the user
/// manually skips away from an external document before its own close event.
#[cfg(target_os = "windows")]
pub(crate) fn close_wps_document(path: &Path) -> Result<(), String> {
    use std::os::windows::process::CommandExt;
    use std::process::Command;

    const SCRIPT: &str = r#"
$ErrorActionPreference = 'Stop'
$path = [Environment]::GetEnvironmentVariable('IRIS_WPS_DOCUMENT')
if ([string]::IsNullOrWhiteSpace($path)) { exit 0 }
$extension = [IO.Path]::GetExtension($path)
if ($extension -ieq '.ppt' -or $extension -ieq '.pptx') {
    $app = $null
    try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('KWPP.Application') }
    catch {
        try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('WPP.Application') }
        catch { exit 0 }
    }
    foreach ($presentation in @($app.Presentations)) {
        try {
            if ([IO.Path]::GetFullPath($presentation.FullName) -ieq [IO.Path]::GetFullPath($path)) {
                $presentation.Close()
            }
        } catch { }
    }
    exit 0
}
$base = [IO.Path]::GetFileName($path)
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class IrisWpsWindowCloser {
    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
}
'@
Get-Process -ErrorAction SilentlyContinue | ForEach-Object {
    try {
        $_.Refresh()
        if ($_.MainWindowHandle -ne 0 -and
            $_.MainWindowTitle.IndexOf($base, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
            [void][IrisWpsWindowCloser]::PostMessage($_.MainWindowHandle, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)
        }
    } catch { }
}
"#;

    let output = Command::new("powershell.exe")
        .args([
            "-NoLogo", "-NoProfile", "-NonInteractive", "-STA",
            "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass", "-Command", SCRIPT,
        ])
        .env("IRIS_WPS_DOCUMENT", path)
        .creation_flags(0x0800_0000)
        .output()
        .map_err(|error| format!("无法关闭 WPS 文档窗口：{error}"))?;
    if output.status.success() {
        Ok(())
    } else {
        Err(String::from_utf8_lossy(&output.stderr).trim().to_owned())
    }
}

#[cfg(not(target_os = "windows"))]
pub(crate) fn close_wps_document(_path: &Path) -> Result<(), String> {
    Ok(())
}

#[cfg(target_os = "windows")]
const PDF_SCRIPT: &str = r#"
$ErrorActionPreference = 'Stop'
$path = [Environment]::GetEnvironmentVariable('IRIS_WPS_DOCUMENT')
if ([string]::IsNullOrWhiteSpace($path) -or -not [IO.File]::Exists($path)) {
    throw 'The PDF file does not exist.'
}

$roots = @()
if ($env:ProgramFiles) { $roots += (Join-Path $env:ProgramFiles 'Kingsoft\WPS Office') }
if ($env:ProgramFilesX86) { $roots += (Join-Path $env:ProgramFilesX86 'Kingsoft\WPS Office') }
if ($env:LOCALAPPDATA) { $roots += (Join-Path $env:LOCALAPPDATA 'Kingsoft\WPS Office') }

$launcher = $null
foreach ($root in $roots) {
    if (-not (Test-Path -LiteralPath $root -PathType Container)) { continue }
    $direct = @(
        (Join-Path $root 'ksolaunch.exe'),
        (Join-Path $root 'office6\ksolaunch.exe')
    )
    $launcher = $direct | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
    if ($launcher) { break }
    $launcher = Get-ChildItem -LiteralPath $root -Filter 'ksolaunch.exe' -File -Recurse -ErrorAction SilentlyContinue |
        Select-Object -First 1 -ExpandProperty FullName
    if ($launcher) { break }
}
if (-not $launcher) {
    throw 'Could not find KSO Launcher (ksolaunch.exe) in the installed WPS Office folders.'
}

$base = [IO.Path]::GetFileName($path)
$arguments = '"' + $path.Replace('"', '""') + '"'
$start = New-Object System.Diagnostics.ProcessStartInfo
$start.FileName = $launcher
$start.Arguments = $arguments
$start.UseShellExecute = $false
$null = [System.Diagnostics.Process]::Start($start)

# KSO Launcher may hand the file to an existing WPS PDF process and exit
# immediately. Find the actual visible window for this document, not the
# transient launcher process, and wait for that window to disappear.
$deadline = [DateTime]::UtcNow.AddSeconds(90)
$windowProcess = $null
while ([DateTime]::UtcNow -lt $deadline) {
    $windowProcess = Get-Process -ErrorAction SilentlyContinue |
        Where-Object {
            try {
                $_.Refresh()
                $_.MainWindowHandle -ne 0 -and
                $_.MainWindowTitle.IndexOf($base, [StringComparison]::OrdinalIgnoreCase) -ge 0
            } catch { $false }
        } |
        Select-Object -First 1
    if ($windowProcess) { break }
    Start-Sleep -Milliseconds 350
}
if (-not $windowProcess) {
    throw 'WPS PDF was started, but its document window could not be detected. Check the WPS PDF installation and file association.'
}

$windowProcessId = $windowProcess.Id
while ($true) {
    $current = Get-Process -Id $windowProcessId -ErrorAction SilentlyContinue
    if (-not $current) { break }
    $current.Refresh()
    if ($current.MainWindowHandle -eq 0 -or
        $current.MainWindowTitle.IndexOf($base, [StringComparison]::OrdinalIgnoreCase) -lt 0) {
        break
    }
    Start-Sleep -Milliseconds 350
}
"#;

#[cfg(target_os = "windows")]
const PRESENTATION_SCRIPT: &str = r#"
$ErrorActionPreference = 'Stop'
$path = [Environment]::GetEnvironmentVariable('IRIS_WPS_DOCUMENT')
if ([string]::IsNullOrWhiteSpace($path) -or -not [IO.File]::Exists($path)) {
    throw 'The presentation file does not exist.'
}
$app = $null
$presentation = $null
try {
    try { $app = New-Object -ComObject 'KWPP.Application' -ErrorAction Stop }
    catch { $app = New-Object -ComObject 'WPP.Application' -ErrorAction Stop }

    $presentation = $app.Presentations.Open($path, -1, 0, -1)
    $null = $presentation.SlideShowSettings.Run()

    # Do not return to Iris merely because COM successfully launched WPS.
    # The queue advances only after this specific slideshow window is closed.
    while ($true) {
        try {
            $showWindow = $presentation.SlideShowWindow
            if ($null -eq $showWindow) { break }
            $state = $showWindow.View.State
            if ($state -eq 3) { break } # ppSlideShowDone
        } catch {
            break
        }
        Start-Sleep -Milliseconds 350
    }
    try { $presentation.Close() } catch { }
    exit 0
}
catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    try { if ($presentation) { $presentation.Close() } } catch { }
    exit 1
}
"#;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn document_state_ignores_stale_wps_completion() {
        let mut state = DocumentState::default();
        let first = state.start(PathBuf::from("first.pdf"));
        let second = state.start(PathBuf::from("second.pptx"));
        assert_ne!(first, second);
        assert!(!state.finish(first));
        assert_eq!(state.path(), Some(Path::new("second.pptx")));
        assert!(state.finish(second));
        assert!(!state.is_active());
    }

    #[test]
    fn document_extensions_include_pdf_and_both_presentation_formats() {
        assert!(is_pdf_path(Path::new("file.PDF")) || !cfg!(target_os = "windows"));
        assert!(is_presentation_path(Path::new("file.PPT")));
        assert!(is_presentation_path(Path::new("file.PPTX")));
        assert!(is_document_path(Path::new("file.PDF")) || !cfg!(target_os = "windows"));
    }
}
