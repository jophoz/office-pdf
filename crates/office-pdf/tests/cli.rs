//! The program as an isolated process: its limits hold for the whole of it.

use std::path::PathBuf;
use std::process::{Command, Output};

fn fixture() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/fixtures/pptx/probe-text-box/input.pptx")
}

fn run(name: &str, options: &[&str]) -> (Output, bool) {
    let pdf = std::env::temp_dir().join(format!("office-pdf-{}-{name}.pdf", std::process::id()));
    let output = Command::new(env!("CARGO_BIN_EXE_office-pdf"))
        .args(options)
        .arg(fixture())
        .arg(&pdf)
        .output()
        .unwrap();
    let written = pdf.exists();
    let _ = std::fs::remove_file(&pdf);
    (output, written)
}

#[test]
fn converts_within_its_limits() {
    let (output, written) = run("ok", &["--timeout", "120", "--max-memory", "1024"]);
    assert!(output.status.success(), "{output:?}");
    assert!(written);
}

#[test]
fn too_little_memory_ends_the_process_without_a_pdf() {
    let (output, written) = run("memory", &["--max-memory", "1"]);
    assert!(!output.status.success());
    assert!(!written);
}

#[test]
fn wrong_options_show_the_usage() {
    for options in [
        &["--timeout"][..],
        &["--timeout", "0"],
        &["--max-memory", "x"],
        &["--fast"],
        &["a.docx", "b.pdf"],
    ] {
        let (output, _) = run("usage", options);
        assert_eq!(output.status.code(), Some(2), "{options:?}");
    }
}
