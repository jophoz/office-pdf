//! Visual comparison against PDFs exported by Excel and PowerPoint.
//!
//! Fixtures live in `tests/fixtures/<format>/<case>/` with `input.<format>`
//! and the `reference.pdf` Office exported (`tools/office-export`). For each
//! one with a converter, `tests/visual.rs` converts the input, rasterizes both
//! PDFs with mutool and scores every page (Jaccard on ink pixels, SSIM).
//! Output goes to `target/visual/<format>/<case>/`.

pub mod metrics;

use image::GenericImageView;
use std::collections::BTreeMap;
use std::fs;
use std::path::{Path, PathBuf};

pub use metrics::{compare_and_diff, mutool_available, ssim_score};

/// Converts `input` to a PDF at `output`.
pub type Converter = fn(input: &Path, output: &Path) -> Result<(), String>;

/// The converter for a fixture format (`xlsx`, `pptx`); None for formats
/// without one yet.
pub fn converter_for(format: &str) -> Option<Converter> {
    match format {
        "xlsx" => Some(convert_xlsx),
        "pptx" => Some(convert_pptx),
        _ => None,
    }
}

fn convert_xlsx(input: &Path, output: &Path) -> Result<(), String> {
    let bytes = fs::read(input).map_err(|e| format!("{}: {e}", input.display()))?;
    // `&F` in headers prints the workbook's file name, as Excel does; the
    // print time (`TODAY()`, time periods) is the reference's export time.
    let options = xlsx_pdf::Options {
        file_name: input.file_name().and_then(|n| n.to_str()),
        now: input
            .parent()
            .and_then(|dir| fs::read(dir.join("reference.pdf")).ok())
            .and_then(|pdf| creation_serial(&pdf)),
        ..Default::default()
    };
    let pdf = xlsx_pdf::convert(bytes, &options).map_err(|e| e.to_string())?;
    fs::write(output, pdf).map_err(|e| format!("{}: {e}", output.display()))
}

/// A PDF's `/CreationDate` (`D:YYYYMMDDHHmmSS`, local time) as an Excel
/// serial in the 1900 system.
fn creation_serial(pdf: &[u8]) -> Option<f64> {
    let key = b"/CreationDate(D:";
    let start = pdf.windows(key.len()).position(|w| w == key)? + key.len();
    let digits = std::str::from_utf8(pdf.get(start..start + 14)?).ok()?;
    let part = |a: usize, b: usize| digits.get(a..b)?.parse::<i64>().ok();
    let (y, m, d) = (part(0, 4)?, part(4, 6)?, part(6, 8)?);
    let secs = part(8, 10)? * 3600 + part(10, 12)? * 60 + part(12, 14)?;
    // Days from 1899-12-30 (serial 0 for dates after February 1900).
    let days = |y: i64, m: i64, d: i64| {
        let y = if m <= 2 { y - 1 } else { y };
        let era = y.div_euclid(400);
        let yoe = y - era * 400;
        let doy = (153 * ((m + 9) % 12) + 2) / 5 + d - 1;
        era * 146_097 + yoe * 365 + yoe / 4 - yoe / 100 + doy
    };
    Some((days(y, m, d) - days(1899, 12, 30)) as f64 + secs as f64 / 86_400.0)
}

fn convert_pptx(input: &Path, output: &Path) -> Result<(), String> {
    let bytes = fs::read(input).map_err(|e| format!("{}: {e}", input.display()))?;
    let pdf = pptx_pdf::convert(bytes, &Default::default()).map_err(|e| e.to_string())?;
    fs::write(output, pdf).map_err(|e| format!("{}: {e}", output.display()))
}

/// The workspace root (two levels above this crate).
pub fn workspace_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .ancestors()
        .nth(2)
        .map(Path::to_path_buf)
        .unwrap_or_else(|| PathBuf::from("."))
}

#[derive(Clone, Debug)]
pub struct Fixture {
    /// `xlsx` or `pptx`: the directory under tests/fixtures and the input's
    /// extension.
    pub format: String,
    pub name: String,
    pub dir: PathBuf,
}

impl Fixture {
    pub fn input(&self) -> PathBuf {
        self.dir.join(format!("input.{}", self.format))
    }

    pub fn reference(&self) -> PathBuf {
        self.dir.join("reference.pdf")
    }

    /// `target/visual/<format>/<case>/`.
    pub fn output_dir(&self) -> PathBuf {
        workspace_root()
            .join("target/visual")
            .join(&self.format)
            .join(&self.name)
    }

    pub fn key(&self) -> String {
        format!("{}/{}", self.format, self.name)
    }
}

/// Every `tests/fixtures/<format>/<case>/` holding both its input and a
/// reference, sorted by key.
pub fn discover_fixtures() -> Vec<Fixture> {
    discover_fixtures_in(&workspace_root().join("tests/fixtures"))
}

/// Every `<root>/<format>/<case>/` holding both its input and a reference,
/// sorted by key; or, for a root of cases (a corpus kept outside the
/// repository), every `<root>/<case>/` with an `input.xlsx` or `input.pptx`.
pub fn discover_fixtures_in(root: &Path) -> Vec<Fixture> {
    let mut out = Vec::new();
    if let Ok(entries) = fs::read_dir(root) {
        for entry in entries.flatten() {
            let dir = entry.path();
            let name = entry.file_name().to_string_lossy().into_owned();
            for format in ["xlsx", "pptx"] {
                let fixture = Fixture {
                    format: format.into(),
                    name: name.clone(),
                    dir: dir.clone(),
                };
                if fixture.input().is_file() && fixture.reference().is_file() {
                    out.push(fixture);
                }
            }
        }
    }
    for format in ["xlsx", "pptx"] {
        let Ok(entries) = fs::read_dir(root.join(format)) else {
            continue;
        };
        for entry in entries.flatten() {
            let dir = entry.path();
            let name = entry.file_name().to_string_lossy().into_owned();
            let fixture = Fixture {
                format: format.into(),
                name,
                dir,
            };
            if fixture.input().is_file() && fixture.reference().is_file() {
                out.push(fixture);
            }
        }
    }
    out.sort_by_key(Fixture::key);
    out
}

#[derive(Clone, Debug, PartialEq)]
pub struct PageScore {
    pub page: usize,
    pub jaccard: f64,
    pub ssim: f64,
}

#[derive(Clone, Debug)]
pub struct Comparison {
    pub pages: Vec<PageScore>,
    pub reference_pages: usize,
    pub generated_pages: usize,
}

impl Comparison {
    /// Mean over the compared pages; a missing or extra page scores 0.
    pub fn mean(&self, f: impl Fn(&PageScore) -> f64) -> f64 {
        let n = self.reference_pages.max(self.generated_pages);
        if n == 0 {
            return 1.0;
        }
        self.pages.iter().map(f).sum::<f64>() / n as f64
    }
}

/// Rasterize both PDFs into `out` (`reference/`, `generated/`), score each
/// page pair and write `diff/page_NNN.png`.
pub fn compare_pdfs(reference: &Path, generated: &Path, out: &Path) -> Result<Comparison, String> {
    let ref_dir = out.join("reference");
    let gen_dir = out.join("generated");
    let diff_dir = out.join("diff");
    metrics::ensure_screenshots(reference, &ref_dir)?;
    metrics::ensure_screenshots(generated, &gen_dir)?;
    fs::create_dir_all(&diff_dir).map_err(|e| e.to_string())?;
    let ref_pages = metrics::collect_page_pngs(&ref_dir).map_err(|e| e.to_string())?;
    let gen_pages = metrics::collect_page_pngs(&gen_dir).map_err(|e| e.to_string())?;
    let mut pages = Vec::new();
    for (i, (r, g)) in ref_pages.iter().zip(&gen_pages).enumerate() {
        let open = |p: &Path| image::open(p).map_err(|e| format!("{}: {e}", p.display()));
        let (img_ref, img_gen) = (open(r)?, open(g)?);
        // A page of another size (or orientation) is wrong as a whole.
        let (a, b) = (img_ref.dimensions(), img_gen.dimensions());
        if a.0.abs_diff(b.0) > 2 || a.1.abs_diff(b.1) > 2 {
            pages.push(PageScore {
                page: i + 1,
                jaccard: 0.0,
                ssim: 0.0,
            });
            continue;
        }
        let page = metrics::compare_and_diff(&img_ref, &img_gen)?;
        page.diff_img
            .save(diff_dir.join(format!("page_{:03}.png", i + 1)))
            .map_err(|e| e.to_string())?;
        pages.push(PageScore {
            page: i + 1,
            jaccard: page.jaccard,
            ssim: metrics::ssim_score(&img_ref, &img_gen)?,
        });
    }
    Ok(Comparison {
        pages,
        reference_pages: ref_pages.len(),
        generated_pages: gen_pages.len(),
    })
}

/// How far a score may fall below its baseline before it is a regression.
pub const TOLERANCE: f64 = 0.002;

/// A fixture's accepted scores.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Baseline {
    pub pages: usize,
    pub jaccard: f64,
    pub ssim: f64,
}

impl Baseline {
    pub fn of(cmp: &Comparison) -> Self {
        Self {
            pages: cmp.generated_pages,
            jaccard: cmp.mean(|p| p.jaccard),
            ssim: cmp.mean(|p| p.ssim),
        }
    }

    /// Why `now` is worse than this baseline, if it is.
    pub fn regression(&self, now: &Self) -> Option<String> {
        if now.pages != self.pages {
            return Some(format!("{} pages, baseline {}", now.pages, self.pages));
        }
        let fell = |name, now: f64, base: f64| {
            (now < base - TOLERANCE).then(|| format!("{name} {now:.4}, baseline {base:.4}"))
        };
        fell("jaccard", now.jaccard, self.jaccard).or_else(|| fell("ssim", now.ssim, self.ssim))
    }
}

/// `tests/baselines.tsv`: fixture key, pages, Jaccard, SSIM.
pub fn baselines_path() -> PathBuf {
    workspace_root().join("tests").join("baselines.tsv")
}

pub fn parse_baselines(text: &str) -> BTreeMap<String, Baseline> {
    text.lines()
        .filter(|l| !l.starts_with('#'))
        .filter_map(|l| {
            let mut f = l.split('\t');
            Some((
                f.next()?.to_string(),
                Baseline {
                    pages: f.next()?.parse().ok()?,
                    jaccard: f.next()?.parse().ok()?,
                    ssim: f.next()?.trim().parse().ok()?,
                },
            ))
        })
        .collect()
}

pub fn format_baselines(baselines: &BTreeMap<String, Baseline>) -> String {
    let mut out = String::from("# fixture\tpages\tjaccard\tssim\n");
    for (key, b) in baselines {
        out.push_str(&format!(
            "{key}\t{}\t{:.4}\t{:.4}\n",
            b.pages, b.jaccard, b.ssim
        ));
    }
    out
}

/// `scores.json` for one comparison, written next to its images.
pub fn write_scores(out: &Path, cmp: &Comparison) -> Result<(), String> {
    let pages: Vec<String> = cmp
        .pages
        .iter()
        .map(|p| {
            format!(
                r#"{{"page": {}, "jaccard": {:.4}, "ssim": {:.4}}}"#,
                p.page, p.jaccard, p.ssim
            )
        })
        .collect();
    let json = format!(
        "{{\n  \"reference_pages\": {},\n  \"generated_pages\": {},\n  \"jaccard\": {:.4},\n  \"ssim\": {:.4},\n  \"pages\": [\n    {}\n  ]\n}}\n",
        cmp.reference_pages,
        cmp.generated_pages,
        cmp.mean(|p| p.jaccard),
        cmp.mean(|p| p.ssim),
        pages.join(",\n    ")
    );
    fs::write(out.join("scores.json"), json).map_err(|e| e.to_string())
}

#[cfg(test)]
mod tests {
    use super::*;
    use image::{DynamicImage, Rgb, RgbImage};

    /// White page with a black bar `shift` pixels down.
    fn page(shift: u32) -> DynamicImage {
        DynamicImage::ImageRgb8(RgbImage::from_fn(64, 64, |x, y| {
            if (10..54).contains(&x) && (20 + shift..28 + shift).contains(&y) {
                Rgb([0, 0, 0])
            } else {
                Rgb([255, 255, 255])
            }
        }))
    }

    #[test]
    fn identical_pages_score_one() {
        let r = compare_and_diff(&page(0), &page(0)).unwrap();
        assert_eq!(r.jaccard, 1.0);
        assert!((ssim_score(&page(0), &page(0)).unwrap() - 1.0).abs() < 1e-9);
    }

    #[test]
    fn small_vertical_shift_hurts_jaccard_not_ssim() {
        let r = compare_and_diff(&page(0), &page(3)).unwrap();
        // 8-row bars overlapping by 5 rows: 5/11.
        assert!((r.jaccard - 5.0 / 11.0).abs() < 1e-9, "{}", r.jaccard);
        let s = ssim_score(&page(0), &page(3)).unwrap();
        assert!(s > 0.99, "{s}");
    }

    #[test]
    fn baselines_round_trip_and_catch_regressions() {
        let base = Baseline {
            pages: 2,
            jaccard: 0.5,
            ssim: 0.9,
        };
        let map = BTreeMap::from([("xlsx/a".to_string(), base)]);
        assert_eq!(parse_baselines(&format_baselines(&map)), map);
        let with = |pages, jaccard, ssim| Baseline {
            pages,
            jaccard,
            ssim,
        };
        assert_eq!(base.regression(&with(2, 0.499, 0.95)), None);
        assert!(base.regression(&with(2, 0.49, 0.9)).is_some());
        assert!(base.regression(&with(2, 0.5, 0.89)).is_some());
        assert!(base.regression(&with(3, 0.5, 0.9)).is_some());
    }

    #[test]
    fn missing_pages_count_as_zero() {
        let cmp = Comparison {
            pages: vec![PageScore {
                page: 1,
                jaccard: 1.0,
                ssim: 1.0,
            }],
            reference_pages: 2,
            generated_pages: 1,
        };
        assert_eq!(cmp.mean(|p| p.jaccard), 0.5);
    }

    #[test]
    fn creation_dates_become_serials() {
        let pdf = b"<</CreationDate(D:20251231183000-03'00')>>";
        assert_eq!(super::creation_serial(pdf), Some(46_022.770_833_333_336));
    }
}
