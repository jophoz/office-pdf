//! Visual comparison of every fixture against its Office reference, and a
//! self-check of the pipeline. Without mutool the tests skip (with a note),
//! or fail when `OFFICE_PDF_REQUIRE_MUTOOL=1`; fixtures without a converter
//! for their format are listed and skipped.

use std::sync::atomic::{AtomicUsize, Ordering};

use visual_test::{
    Baseline, Fixture, baselines_path, compare_pdfs, converter_for, discover_fixtures,
    format_baselines, mutool_available, parse_baselines, write_scores,
};

fn mutool_or_skip(test: &str) -> bool {
    if mutool_available() {
        return true;
    }
    let required = std::env::var_os("OFFICE_PDF_REQUIRE_MUTOOL").is_some_and(|v| v == "1");
    assert!(
        !required,
        "{test}: mutool not found (PATH or OFFICE_PDF_MUTOOL) and OFFICE_PDF_REQUIRE_MUTOOL=1"
    );
    eprintln!("{test}: mutool not found (PATH or OFFICE_PDF_MUTOOL); skipped");
    false
}

/// `check` of every fixture, on a few threads, in the fixtures' order.
fn for_each<T: Send>(fixtures: &[Fixture], check: impl Fn(&Fixture) -> T + Sync) -> Vec<T> {
    let workers = std::thread::available_parallelism().map_or(1, |n| (n.get() / 4).clamp(1, 4));
    let next = AtomicUsize::new(0);
    let mut done: Vec<(usize, T)> = std::thread::scope(|scope| {
        let threads: Vec<_> = (0..workers)
            .map(|_| {
                scope.spawn(|| {
                    let mut own = Vec::new();
                    loop {
                        let i = next.fetch_add(1, Ordering::Relaxed);
                        let Some(f) = fixtures.get(i) else {
                            return own;
                        };
                        own.push((i, check(f)));
                    }
                })
            })
            .collect();
        threads
            .into_iter()
            .flat_map(|t| t.join().unwrap_or_else(|e| std::panic::resume_unwind(e)))
            .collect()
    });
    done.sort_by_key(|(i, _)| *i);
    done.into_iter().map(|(_, t)| t).collect()
}

/// Each reference compared with itself scores 1.0: rasterization, page
/// pairing and both metrics work on Office's PDFs.
#[test]
fn references_match_themselves() {
    if !mutool_or_skip("references_match_themselves") {
        return;
    }
    let fixtures = discover_fixtures();
    if fixtures.is_empty() {
        eprintln!("references_match_themselves: no fixtures under tests/fixtures; skipped");
    }
    for_each(&fixtures, |f| {
        let out = f.output_dir().join("self");
        let cmp = compare_pdfs(&f.reference(), &f.reference(), &out)
            .unwrap_or_else(|e| panic!("{}: {e}", f.key()));
        assert!(cmp.reference_pages > 0, "{}: no pages", f.key());
        for p in &cmp.pages {
            assert_eq!(p.jaccard, 1.0, "{} page {}", f.key(), p.page);
            assert!((p.ssim - 1.0).abs() < 1e-9, "{} page {}", f.key(), p.page);
        }
    });
}

/// Converts each fixture that has a converter and writes its scores to
/// `target/visual/<format>/<case>/scores.json`. A score below
/// `tests/baselines.tsv` or a fixture missing from it fails;
/// `OFFICE_PDF_ACCEPT_BASELINES=1` writes the current scores there.
#[test]
fn fixtures_against_references() {
    if !mutool_or_skip("fixtures_against_references") {
        return;
    }
    let mut failures = Vec::new();
    let accept = std::env::var_os("OFFICE_PDF_ACCEPT_BASELINES").is_some_and(|v| v == "1");
    let mut baselines =
        parse_baselines(&std::fs::read_to_string(baselines_path()).unwrap_or_default());
    let fixtures = discover_fixtures();
    let scores = for_each(&fixtures, |f| {
        let Some(convert) = converter_for(&f.format) else {
            eprintln!("{}: no {} converter yet; skipped", f.key(), f.format);
            return Ok(None);
        };
        let out = f.output_dir();
        std::fs::create_dir_all(&out).map_err(|e| e.to_string())?;
        let generated = out.join("generated.pdf");
        convert(&f.input(), &generated)?;
        let cmp = compare_pdfs(&f.reference(), &generated, &out)?;
        write_scores(&out, &cmp)?;
        eprintln!(
            "{}: jaccard {:.4} ssim {:.4}",
            f.key(),
            cmp.mean(|p| p.jaccard),
            cmp.mean(|p| p.ssim)
        );
        Ok(Some(Baseline::of(&cmp)))
    });
    for (f, score) in fixtures.iter().zip(scores) {
        let result: Result<(), String> = match score {
            Ok(None) => Ok(()),
            Ok(Some(now)) if accept => {
                baselines.insert(f.key(), now);
                Ok(())
            }
            Ok(Some(now)) => match baselines.get(&f.key()) {
                Some(base) => base.regression(&now).map_or(Ok(()), Err),
                None => Err("no baseline".to_string()),
            },
            Err(e) => Err(e),
        };
        if let Err(e) = result {
            failures.push(format!("{}: {e}", f.key()));
        }
    }
    if accept && failures.is_empty() {
        std::fs::write(baselines_path(), format_baselines(&baselines)).unwrap();
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}
