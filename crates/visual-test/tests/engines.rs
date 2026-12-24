//! Another engine against the Office references, beside ours: the
//! measurement of the office2pdf that the PPTX roadmap asks for before P1–P8.
//! Opt-in (it runs an external program on every fixture):
//!
//! ```text
//! cargo test -p visual-test --test engines -- --ignored --nocapture
//! ```
//!
//! The binary is `OFFICE2PDF_BIN`, or `office2pdf` on the PATH
//! (`cargo install office2pdf-cli`). Pages and scores go to
//! `target/visual-office2pdf/<format>/<case>/{ours,office2pdf}/`, and the
//! table of both engines to `target/visual-office2pdf/summary.tsv`. Nothing
//! fails on a score: a conversion error is a row with no score.
//!
//! `OFFICE_PDF_CORPUS=<dir>` measures, in place of the fixtures, a corpus
//! kept outside the repository (real files are not committed): one folder
//! per case with `input.pptx` or `input.xlsx` and the `reference.pdf` the
//! Office exported; the output goes to `target/visual-corpus/`.

use std::fmt::Write as _;
use std::path::{Path, PathBuf};
use std::process::Command;
use std::time::Instant;

use visual_test::{
    Comparison, compare_pdfs, converter_for, discover_fixtures, discover_fixtures_in,
    mutool_available, workspace_root, write_scores,
};

fn office2pdf() -> Option<PathBuf> {
    if let Some(bin) = std::env::var_os("OFFICE2PDF_BIN") {
        return Some(PathBuf::from(bin));
    }
    let probe = Command::new("office2pdf").arg("--version").output().ok()?;
    probe.status.success().then(|| PathBuf::from("office2pdf"))
}

fn run_office2pdf(bin: &Path, input: &Path, output: &Path) -> Result<(), String> {
    let mut cmd = Command::new(bin);
    cmd.arg(input)
        .arg("-o")
        .arg(output)
        // The fixtures come from a Latin-script Excel (the default is Hangul).
        .args(["--xlsx-ui-script", "latin"]);
    // A sheet without `paperSize` prints on the printer's paper: A4 on the
    // machine that made the references (office2pdf assumes Letter).
    if input.extension().is_some_and(|e| e == "xlsx") {
        cmd.args(["--paper", "a4"]);
    }
    let out = cmd
        .output()
        .map_err(|e| format!("{}: {e}", bin.display()))?;
    if out.status.success() && output.is_file() {
        Ok(())
    } else {
        let err = String::from_utf8_lossy(&out.stderr);
        Err(format!("exit {}: {}", out.status, err.trim()))
    }
}

fn cell(r: &Result<Comparison, String>) -> String {
    match r {
        Ok(c) => format!(
            "{}/{}\t{:.4}\t{:.4}",
            c.generated_pages,
            c.reference_pages,
            c.mean(|p| p.jaccard),
            c.mean(|p| p.ssim)
        ),
        Err(_) => "-\t-\t-".into(),
    }
}

#[test]
#[ignore = "runs office2pdf on every fixture; see the module docs"]
fn office2pdf_against_references() {
    assert!(
        mutool_available(),
        "mutool not found (PATH or OFFICE_PDF_MUTOOL)"
    );
    let bin = office2pdf().expect("office2pdf not found (OFFICE2PDF_BIN or PATH)");
    let (fixtures, root) = match std::env::var_os("OFFICE_PDF_CORPUS") {
        Some(dir) => (
            discover_fixtures_in(Path::new(&dir)),
            workspace_root().join("target/visual-corpus"),
        ),
        None => (
            discover_fixtures(),
            workspace_root().join("target/visual-office2pdf"),
        ),
    };
    assert!(!fixtures.is_empty(), "no cases with input and reference");
    let mut table = String::from(
        "# fixture\tours pages\tours jaccard\tours ssim\toffice2pdf pages\toffice2pdf jaccard\toffice2pdf ssim\n",
    );
    for f in fixtures {
        let measure = |engine: &str, run: &dyn Fn(&Path) -> Result<(), String>| {
            let out = root.join(&f.format).join(&f.name).join(engine);
            std::fs::create_dir_all(&out).map_err(|e| e.to_string())?;
            let generated = out.join("generated.pdf");
            let _ = std::fs::remove_file(&generated);
            let start = Instant::now();
            run(&generated)?;
            eprintln!("{}: {engine} in {:.2?}", f.key(), start.elapsed());
            let cmp = compare_pdfs(&f.reference(), &generated, &out)?;
            write_scores(&out, &cmp)?;
            Ok(cmp)
        };
        let ours = match converter_for(&f.format) {
            Some(convert) => measure("ours", &|pdf| convert(&f.input(), pdf)),
            None => Err("no converter".into()),
        };
        let theirs = measure("office2pdf", &|pdf| run_office2pdf(&bin, &f.input(), pdf));
        for (engine, r) in [("ours", &ours), ("office2pdf", &theirs)] {
            if let Err(e) = r {
                eprintln!("{}: {engine}: {e}", f.key());
            }
        }
        let line = format!("{}\t{}\t{}", f.key(), cell(&ours), cell(&theirs));
        eprintln!("{line}");
        writeln!(table, "{line}").unwrap();
    }
    std::fs::write(root.join("summary.tsv"), table).unwrap();
}
