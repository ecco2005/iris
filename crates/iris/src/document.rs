//! Native document presentation support for Windows.
//!
//! PDF pages are rendered on demand into memory and handed directly to GPUI;
//! no page images are exported to disk. PPTX files are opened by the installed
//! WPS Presentation application through its COM automation interface.

use std::path::{Path, PathBuf};
use std::sync::Arc;

use gpui::RenderImage;

#[derive(Default)]
pub(crate) struct DocumentState {
    pub(crate) pdf: Option<PdfViewer>,
    generation: u64,
}

#[derive(Default)]
pub(crate) struct PdfViewer {
    pub(crate) path: PathBuf,
    pub(crate) page_index: usize,
    pub(crate) page_count: usize,
    pub(crate) requested_page: usize,
    pub(crate) image: Option<Arc<RenderImage>>,
    pub(crate) loading: bool,
    pub(crate) error: Option<String>,
}

impl DocumentState {
    pub(crate) fn clear(&mut self) {
        self.generation = self.generation.wrapping_add(1);
        self.pdf = None;
    }

    pub(crate) fn begin_pdf(&mut self, path: PathBuf) -> (u64, PathBuf, usize) {
        self.generation = self.generation.wrapping_add(1);
        let generation = self.generation;
        self.pdf = Some(PdfViewer {
            path: path.clone(),
            loading: true,
            ..PdfViewer::default()
        });
        (generation, path, 0)
    }

    pub(crate) fn begin_page(&mut self, delta: isize) -> Option<(u64, PathBuf, usize)> {
        let pdf = self.pdf.as_mut()?;
        if pdf.loading || pdf.page_count == 0 {
            return None;
        }
        let target = pdf.page_index.checked_add_signed(delta)?;
        if target >= pdf.page_count || target > i32::MAX as usize {
            return None;
        }
        self.generation = self.generation.wrapping_add(1);
        pdf.requested_page = target;
        pdf.loading = true;
        pdf.error = None;
        Some((self.generation, pdf.path.clone(), target))
    }

    pub(crate) fn finish_page(
        &mut self,
        generation: u64,
        page_count: usize,
        image: Arc<RenderImage>,
    ) -> bool {
        if generation != self.generation {
            return false;
        }
        let Some(pdf) = self.pdf.as_mut() else {
            return false;
        };
        pdf.page_count = page_count;
        pdf.page_index = pdf.requested_page;
        pdf.image = Some(image);
        pdf.loading = false;
        pdf.error = None;
        true
    }

    pub(crate) fn fail_page(&mut self, generation: u64, error: String) -> bool {
        if generation != self.generation {
            return false;
        }
        let Some(pdf) = self.pdf.as_mut() else {
            return false;
        };
        pdf.loading = false;
        pdf.error = Some(error);
        true
    }

    pub(crate) fn page_label(&self) -> Option<String> {
        let pdf = self.pdf.as_ref()?;
        if pdf.page_count == 0 {
            return Some(if pdf.loading {
                "正在打开 PDF…".to_owned()
            } else if pdf.error.is_some() {
                "PDF 加载失败".to_owned()
            } else {
                "PDF 无可显示页面".to_owned()
            });
        }
        Some(format!(
            "第 {} / {} 页    ← → 翻页",
            pdf.page_index + 1,
            pdf.page_count
        ))
    }

    pub(crate) fn has_pdf(&self) -> bool {
        self.pdf.is_some()
    }
}

pub(crate) fn is_pdf_path(path: &Path) -> bool {
    cfg!(target_os = "windows")
        && path.extension().is_some_and(|ext| ext.eq_ignore_ascii_case("pdf"))
}

pub(crate) fn is_presentation_path(path: &Path) -> bool {
    cfg!(target_os = "windows")
        && path.extension().is_some_and(|ext| ext.eq_ignore_ascii_case("pptx"))
}

#[cfg(target_os = "windows")]
pub(crate) fn render_pdf_page(
    path: &Path,
    page_index: usize,
) -> Result<(usize, Arc<RenderImage>), String> {
    use pdfium_render::prelude::{PdfRenderConfig, Pdfium};

    if page_index > i32::MAX as usize {
        return Err("PDF 页码超出 PDFium 支持范围".into());
    }
    let metadata = std::fs::metadata(path).map_err(|error| format!("无法读取 PDF 文件：{error}"))?;
    if !metadata.is_file() {
        return Err("所选 PDF 不是普通文件".into());
    }
    if metadata.len() > 1024 * 1024 * 1024 {
        return Err("PDF 文件超过 1 GB，已拒绝打开以避免耗尽内存".into());
    }

    let executable = std::env::current_exe()
        .map_err(|error| format!("无法定位 Iris 程序目录：{error}"))?;
    let directory = executable.parent().unwrap_or_else(|| Path::new("."));
    // CI and development builds may keep the verified PDFium DLL outside the
    // executable directory. Installed packages ship it beside iris.exe, so
    // retain that location as the fallback for normal end-user launches.
    let library = std::env::var_os("IRIS_PDFIUM_DLL")
        .map(PathBuf::from)
        .filter(|path| path.is_file())
        .unwrap_or_else(|| Pdfium::pdfium_platform_library_name_at_path(directory));
    let bindings = Pdfium::bind_to_library(&library)
        .map_err(|error| format!("无法加载 PDFium 引擎（{}）：{error:?}", library.display()))?;
    let pdfium = Pdfium::new(bindings);
    let document = pdfium
        .load_pdf_from_file(path, None)
        .map_err(|error| format!("PDF 打开失败：{error:?}"))?;
    let page_count_raw = document.pages().len();
    if page_count_raw <= 0 {
        return Err("PDF 文件没有页面".into());
    }
    let page_count = usize::try_from(page_count_raw).map_err(|_| "PDF 页面数量无效")?;
    let page = document
        .pages()
        .get(page_index as i32)
        .map_err(|error| format!("无法读取 PDF 第 {} 页：{error:?}", page_index + 1))?;
    let bitmap = page
        .render_with_config(
            &PdfRenderConfig::new()
                .set_target_width(1920)
                .set_maximum_height(3000),
        )
        .map_err(|error| format!("PDF 页面渲染失败：{error:?}"))?
        .as_image()
        .map_err(|error| format!("PDF 页面图像生成失败：{error:?}"))?
        .into_rgba8();
    let image = Arc::new(RenderImage::new([image::Frame::new(bitmap)]));
    Ok((page_count, image))
}

#[cfg(not(target_os = "windows"))]
pub(crate) fn render_pdf_page(
    _path: &Path,
    _page_index: usize,
) -> Result<(usize, Arc<RenderImage>), String> {
    Err("当前平台尚未集成 PDFium".into())
}

#[cfg(target_os = "windows")]
pub(crate) fn launch_wps_presentation(path: &Path) -> Result<(), String> {
    use std::os::windows::process::CommandExt;
    use std::process::Command;

    // The path is passed only as an environment value, never interpolated into
    // PowerShell source. Do not set Application.Visible: WPS exposes it as read-only.
    const SCRIPT: &str = r#"
$ErrorActionPreference = 'Stop'
$path = [Environment]::GetEnvironmentVariable('IRIS_WPS_PRESENTATION')
if ([string]::IsNullOrWhiteSpace($path) -or -not [IO.File]::Exists($path)) {
    throw 'Presentation file does not exist.'
}
$app = $null
try {
    try { $app = New-Object -ComObject 'KWPP.Application' -ErrorAction Stop }
    catch { $app = New-Object -ComObject 'WPP.Application' -ErrorAction Stop }
    $presentation = $app.Presentations.Open($path, -1, 0, -1)
    $showWindow = $presentation.SlideShowSettings.Run()
    try { $showWindow.Activate() } catch { }
    try { $app.Activate() } catch { }
    exit 0
}
catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
}
"#;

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
            SCRIPT,
        ])
        .env("IRIS_WPS_PRESENTATION", path)
        .creation_flags(0x0800_0000)
        .output()
        .map_err(|error| format!("无法启动 Windows PowerShell：{error}"))?;
    if output.status.success() {
        Ok(())
    } else {
        let detail = String::from_utf8_lossy(&output.stderr).trim().to_owned();
        Err(if detail.is_empty() {
            "WPS 无法打开此演示文稿。请确认 64 位 WPS Office 已正确安装。".into()
        } else {
            format!("WPS 演示启动失败：{}", detail.chars().take(600).collect::<String>())
        })
    }
}

#[cfg(not(target_os = "windows"))]
pub(crate) fn launch_wps_presentation(_path: &Path) -> Result<(), String> {
    Err("当前平台不支持 WPS 演示自动化".into())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn stale_pdf_render_cannot_replace_a_new_document() {
        let mut state = DocumentState::default();
        let (old_generation, _, _) = state.begin_pdf(PathBuf::from("old.pdf"));
        state.clear();
        let (new_generation, _, _) = state.begin_pdf(PathBuf::from("new.pdf"));
        assert_ne!(old_generation, new_generation);
        assert!(!state.fail_page(old_generation, "stale".into()));
        assert!(state.pdf.as_ref().is_some_and(|pdf| pdf.path.ends_with("new.pdf")));
    }

    #[test]
    fn pdf_navigation_supports_pdfium_i32_page_indices() {
        let mut state = DocumentState::default();
        let (generation, _, _) = state.begin_pdf(PathBuf::from("large.pdf"));
        let image = Arc::new(RenderImage::new([image::Frame::new(
            image::RgbaImage::new(1, 1),
        )]));
        assert!(state.finish_page(generation, i32::MAX as usize, image));

        let pdf = state.pdf.as_mut().expect("PDF state");
        pdf.page_index = u16::MAX as usize;
        pdf.requested_page = pdf.page_index;

        let (_, _, next_page) = state
            .begin_page(1)
            .expect("PDFium page indexes above u16::MAX remain navigable");
        assert_eq!(next_page, u16::MAX as usize + 1);
    }

    #[test]
    fn pdf_pages_are_bounded_and_only_one_request_is_active() {
        let mut state = DocumentState::default();
        let (generation, _, page) = state.begin_pdf(PathBuf::from("test.pdf"));
        assert_eq!(page, 0);
        assert!(state.begin_page(1).is_none());
        assert!(state.finish_page(generation, 2, Arc::new(RenderImage::new([image::Frame::new(image::RgbaImage::new(1, 1))]))));
        let (next_generation, _, next_page) = state.begin_page(1).expect("next page");
        assert_eq!(next_page, 1);
        assert!(state.begin_page(1).is_none());
        assert!(state.finish_page(next_generation, 2, Arc::new(RenderImage::new([image::Frame::new(image::RgbaImage::new(1, 1))]))));
        assert!(state.begin_page(1).is_none());
        assert!(state.begin_page(-1).is_some());
    }
}
