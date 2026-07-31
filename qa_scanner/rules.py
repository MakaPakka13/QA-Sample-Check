from dataclasses import dataclass


@dataclass(frozen=True)
class ParsedScan:
    scan_code: str
    polarity: str
    process: str
    large_lot: str


POLARITY_MAP = {
    "A": "Anoda",
    "C": "Katoda",
}

PROCESS_MAP = {
    "C": "Coating",
    "R": "Roll Press",
}


def parse_scan_code(raw_code: str) -> ParsedScan:
    scan_code = raw_code.strip().upper()

    if len(scan_code) < 9:
        raise ValueError("Kod musi mieć minimum 9 znaków.")

    polarity_marker = scan_code[1]
    if polarity_marker not in POLARITY_MAP:
        raise ValueError("Drugi znak kodu musi być A (Anoda) lub C (Katoda).")

    process_marker = scan_code[8]

    return ParsedScan(
        scan_code=scan_code,
        polarity=POLARITY_MAP[polarity_marker],
        process=PROCESS_MAP.get(process_marker, "Slitting"),
        large_lot=scan_code[:7],
    )
