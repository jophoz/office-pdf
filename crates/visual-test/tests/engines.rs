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
//! `target/visual-office2pdf/<format>/<case>/`, and the table of both engines
//! to `target/visual-office2pdf/summary.tsv`. Nothing fails on a score: a
//! conversion error is a row with no score.

use std::fmt::Write as _;
use std::path::{Path, PathBuf};
use std::process::Command;

use visual_test::{
    Comparison, compare_pdfs, converter_for, discover_fixtures, mutool_available, workspace_root,
    write_scores,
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
    let root = workspace_root().join("target/visual-office2pdf");
    let mut table = String::from(
        "# fixture\tours pages\tours jaccard\tours ssim\toffice2pdf pages\toffice2pdf jaccard\toffice2pdf ssim\n",
    );
    for f in discover_fixtures() {
        let out = root.join(&f.format).join(&f.name);
        std::fs::create_dir_all(&out).unwrap();
        let generated = out.join("generated.pdf");
        let _ = std::fs::remove_file(&generated);
        let theirs = run_office2pdf(&bin, &f.input(), &generated).and_then(|()| {
            let cmp = compare_pdfs(&f.reference(), &generated, &out)?;
            write_scores(&out, &cmp)?;
            Ok(cmp)
        });
        let ours = match converter_for(&f.format) {
            Some(convert) => {
                let dir = f.output_dir();
                std::fs::create_dir_all(&dir).unwrap();
                let pdf = dir.join("generated.pdf");
                convert(&f.input(), &pdf).and_then(|()| compare_pdfs(&f.reference(), &pdf, &dir))
            }
            None => Err("no converter".into()),
        };
        if let Err(e) = &theirs {
            eprintln!("{}: office2pdf: {e}", f.key());
        }
        let line = format!("{}\t{}\t{}", f.key(), cell(&ours), cell(&theirs));
        eprintln!("{line}");
        writeln!(table, "{line}").unwrap();
    }
    std::fs::write(root.join("summary.tsv"), table).unwrap();
}
