use std::io::{self, Read, Write};
use std::process::ExitCode;

const MAX_BYTES: u64 = 2_000_003;

fn main() -> ExitCode {
    let mut input = String::new();
    let mut reader = io::stdin().lock().take(MAX_BYTES + 1);
    if reader.read_to_string(&mut input).is_err() || input.len() as u64 > MAX_BYTES {
        return ExitCode::FAILURE;
    }
    let text = input.strip_prefix('\u{feff}').unwrap_or(&input);
    if text.contains('\0') || text.bytes().all(|b| matches!(b, b' ' | b'\t'..=b'\r')) {
        return ExitCode::FAILURE;
    }
    let mut output = io::stdout().lock();
    if output.write_all(text.as_bytes()).is_err() || output.flush().is_err() {
        return ExitCode::FAILURE;
    }
    ExitCode::SUCCESS
}
