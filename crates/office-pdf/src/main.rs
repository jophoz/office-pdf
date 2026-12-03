//! `office-pdf <entrada.docx|xlsx|pptx> [saída.pdf]`: converte pelo formato
//! detectado; sem saída, troca a extensão da entrada por `.pdf`.

use std::path::PathBuf;
use std::process::ExitCode;

fn main() -> ExitCode {
    let mut args = std::env::args_os().skip(1);
    let Some(input) = args.next().map(PathBuf::from) else {
        eprintln!("uso: office-pdf <entrada.docx|xlsx|pptx> [saída.pdf]");
        return ExitCode::from(2);
    };
    let output = args
        .next()
        .map(PathBuf::from)
        .unwrap_or_else(|| input.with_extension("pdf"));
    let bytes = match std::fs::read(&input) {
        Ok(b) => b,
        Err(e) => {
            eprintln!("{}: {e}", input.display());
            return ExitCode::FAILURE;
        }
    };
    match office_pdf::convert(bytes).map(|pdf| std::fs::write(&output, pdf)) {
        Ok(Ok(())) => ExitCode::SUCCESS,
        Ok(Err(e)) => {
            eprintln!("{}: {e}", output.display());
            ExitCode::FAILURE
        }
        Err(e) => {
            eprintln!("{}: {e}", input.display());
            ExitCode::FAILURE
        }
    }
}
