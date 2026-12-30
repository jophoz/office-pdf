//! `office-pdf [opções] <entrada.docx|xlsx|pptx|svg|emf|wmf> [saída.pdf]`: converte pelo
//! formato detectado; sem saída, troca a extensão da entrada por `.pdf`.
//!
//! Com `--timeout` e `--max-memory` serve de processo isolado para arquivos
//! de desconhecidos: os limites valem para o processo inteiro, também onde os
//! prazos cooperativos dos conversores não alcançam.

use std::alloc::{GlobalAlloc, Layout, System};
use std::ffi::OsString;
use std::path::PathBuf;
use std::process::ExitCode;
use std::sync::atomic::{AtomicBool, AtomicUsize, Ordering};
use std::time::Duration;

const USAGE: &str = "uso: office-pdf [--timeout SEGUNDOS] [--max-memory MB] <entrada.docx|xlsx|pptx|svg|emf|wmf> [saída.pdf]";

/// O código de saída quando o `--timeout` acaba.
const TIMED_OUT: i32 = 3;

/// O alocador do sistema, que recusa o que passar de [`MAX_MEMORY`]: o Rust
/// aborta o processo quando uma alocação falha.
struct Capped;

/// Bytes que o processo pode ter alocados; 0 não limita (nem conta).
static MAX_MEMORY: AtomicUsize = AtomicUsize::new(0);
/// Bytes alocados desde que o limite foi posto. O que foi alocado antes e
/// liberado depois é pouco e fica em zero.
static USED: AtomicUsize = AtomicUsize::new(0);

impl Capped {
    /// Reserva `size` bytes no limite.
    fn take(size: usize) -> bool {
        let max = MAX_MEMORY.load(Ordering::Relaxed);
        if max == 0 {
            return true;
        }
        let used = USED.fetch_add(size, Ordering::Relaxed);
        if used.saturating_add(size) > max {
            USED.fetch_sub(size, Ordering::Relaxed);
            return false;
        }
        true
    }

    fn give(size: usize) {
        if MAX_MEMORY.load(Ordering::Relaxed) != 0 {
            let _ = USED.try_update(Ordering::Relaxed, Ordering::Relaxed, |used| {
                Some(used.saturating_sub(size))
            });
        }
    }
}

// SAFETY: every request goes to `System` with the layout received; the count
// beside it only decides whether to refuse, and null is a valid refusal.
unsafe impl GlobalAlloc for Capped {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        if !Self::take(layout.size()) {
            return std::ptr::null_mut();
        }
        let p = unsafe { System.alloc(layout) };
        if p.is_null() {
            Self::give(layout.size());
        }
        p
    }

    unsafe fn alloc_zeroed(&self, layout: Layout) -> *mut u8 {
        if !Self::take(layout.size()) {
            return std::ptr::null_mut();
        }
        let p = unsafe { System.alloc_zeroed(layout) };
        if p.is_null() {
            Self::give(layout.size());
        }
        p
    }

    unsafe fn realloc(&self, ptr: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
        // The old and the new block may exist at once.
        if !Self::take(new_size) {
            return std::ptr::null_mut();
        }
        let p = unsafe { System.realloc(ptr, layout, new_size) };
        Self::give(if p.is_null() { new_size } else { layout.size() });
        p
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        unsafe { System.dealloc(ptr, layout) };
        Self::give(layout.size());
    }
}

#[global_allocator]
static ALLOCATOR: Capped = Capped;

#[derive(Default)]
struct Args {
    timeout: Option<Duration>,
    max_memory: usize,
    input: PathBuf,
    output: Option<PathBuf>,
}

/// None: o uso está errado.
fn parse(args: impl Iterator<Item = OsString>) -> Option<Args> {
    let mut out = Args::default();
    let mut files = Vec::new();
    let mut args = args;
    while let Some(arg) = args.next() {
        // O valor de uma opção: um inteiro positivo.
        let mut value = || {
            args.next()?
                .to_str()?
                .parse::<u32>()
                .ok()
                .filter(|&n| n > 0)
        };
        if arg == "--timeout" {
            out.timeout = Some(Duration::from_secs(value()?.into()));
        } else if arg == "--max-memory" {
            out.max_memory = usize::try_from(value()?).ok()?.checked_mul(1 << 20)?;
        } else if arg.to_str().is_some_and(|a| a.starts_with("--")) {
            return None;
        } else {
            files.push(PathBuf::from(arg));
        }
    }
    let mut files = files.into_iter();
    out.input = files.next()?;
    out.output = files.next();
    files.next().is_none().then_some(out)
}

/// Um SVG, EMF ou WMF no tamanho dele.
fn picture_pdf(bytes: Vec<u8>) -> Result<Vec<u8>, office_pdf::picture::Error> {
    let drawing = office_pdf::picture::Drawing::read(bytes)?;
    let size = drawing.size();
    drawing.into_pdf(size)
}

fn main() -> ExitCode {
    let Some(args) = parse(std::env::args_os().skip(1)) else {
        eprintln!("{USAGE}");
        return ExitCode::from(2);
    };
    let input = args.input;
    let output = args.output.unwrap_or_else(|| input.with_extension("pdf"));
    MAX_MEMORY.store(args.max_memory, Ordering::Relaxed);
    // Convertido: o prazo não interrompe a gravação do PDF.
    static CONVERTED: AtomicBool = AtomicBool::new(false);
    if let Some(timeout) = args.timeout {
        let name = input.display().to_string();
        let watchdog = std::thread::Builder::new().spawn(move || {
            std::thread::sleep(timeout);
            if !CONVERTED.swap(true, Ordering::AcqRel) {
                eprintln!("{name}: the conversion ran out of time");
                std::process::exit(TIMED_OUT);
            }
        });
        if let Err(e) = watchdog {
            eprintln!("--timeout: {e}");
            return ExitCode::FAILURE;
        }
    }
    let bytes = match std::fs::read(&input) {
        Ok(b) => b,
        Err(e) => {
            eprintln!("{}: {e}", input.display());
            return ExitCode::FAILURE;
        }
    };
    let result = match office_pdf::picture::detect(&bytes) {
        Some(_) => picture_pdf(bytes).map_err(|e| e.to_string()),
        None => office_pdf::convert(bytes).map_err(|e| e.to_string()),
    };
    if CONVERTED.swap(true, Ordering::AcqRel) {
        // O vigia já está encerrando o processo.
        loop {
            std::thread::park();
        }
    }
    match result.map(|pdf| std::fs::write(&output, pdf)) {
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
