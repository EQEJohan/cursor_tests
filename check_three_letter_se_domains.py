#!/usr/bin/env python3
"""Kontrollera lediga trestaviga .se-domäner via IIS Free API."""
from __future__ import annotations

import argparse
import itertools
import string
import sys
import time
from pathlib import Path
from typing import Iterable, Iterator, Optional

import requests

BASE_URLS = {
    "se": "http://free.iis.se/free?q={domain}",
    "nu": "http://free.iis.nu/free?q={domain}",
}
DEFAULT_ALPHABET = string.ascii_lowercase


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Hämtar alla kombinationer av tre tecken och kontrollerar om domänen "
            "är ledig via IIS Free API. Resultatet sparas i en Excel-fil."
        )
    )
    parser.add_argument(
        "--tld",
        choices=sorted(BASE_URLS.keys()),
        default="se",
        help="Vilken toppdomän som ska kontrolleras (standard: se).",
    )
    parser.add_argument(
        "--length",
        type=int,
        default=3,
        help="Antal tecken i domännamnet som ska utvärderas (standard: 3).",
    )
    parser.add_argument(
        "--include-digits",
        action="store_true",
        help="Lägg till siffrorna 0-9 i alfabetet.",
    )
    parser.add_argument(
        "--alphabet",
        default=DEFAULT_ALPHABET,
        help=(
            "Alternativt alfabet att använda. Anges som en sträng utan avgränsare. "
            "Om det kombineras med --include-digits läggs siffror till."
        ),
    )
    parser.add_argument(
        "--max-count",
        type=int,
        help=(
            "Maximalt antal domäner att kontrollera (nyttigt för tester). "
            "Om inget anges kontrolleras alla kombinationer i alfabetet."
        ),
    )
    parser.add_argument(
        "--resume-from",
        help=(
            "Starta från och med denna kombination (t.ex. 'naa' för att hoppa över "
            "allt alfabetiskt före)."
        ),
    )
    parser.add_argument(
        "--rate-limit",
        type=float,
        default=34.0,
        help="Max antal frågor per sekund (standard: 34 enligt IIS).",
    )
    parser.add_argument(
        "--timeout",
        type=float,
        default=5.0,
        help="Timeout i sekunder för HTTP-anrop (standard: 5).",
    )
    parser.add_argument(
        "--retries",
        type=int,
        default=2,
        help="Antal omförsök per domän vid nätverksfel (standard: 2).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("available-three-letter-se.xlsx"),
        help="Sökväg till Excel-filen där lediga domäner sparas.",
    )
    return parser.parse_args()


class RateLimiter:
    """Enkel rate-limiter som säkerställer X frågor per sekund."""

    def __init__(self, per_second: float) -> None:
        if per_second <= 0:
            raise ValueError("Rate limit måste vara större än 0")
        self._interval = 1.0 / per_second
        self._last_call = 0.0

    def wait(self) -> None:
        now = time.monotonic()
        wait_time = self._interval - (now - self._last_call)
        if wait_time > 0:
            time.sleep(wait_time)
            now = time.monotonic()
        self._last_call = now


def iter_candidates(
    alphabet: str,
    length: int,
    resume_from: Optional[str] = None,
) -> Iterator[str]:
    if length <= 0:
        raise ValueError("Längden måste vara minst 1")

    start_token = resume_from.lower() if resume_from else None
    for combo in itertools.product(alphabet, repeat=length):
        candidate = "".join(combo)
        if start_token and candidate < start_token:
            continue
        yield candidate


def query_domain(
    session: requests.Session,
    base_url: str,
    label: str,
    tld: str,
    timeout: float,
    retries: int,
) -> Optional[bool]:
    domain = f"{label}.{tld}"
    url = base_url.format(domain=domain)
    for attempt in range(retries + 1):
        try:
            response = session.get(url, timeout=timeout)
            response.raise_for_status()
        except requests.RequestException as exc:
            if attempt == retries:
                print(f"Misslyckades med {domain}: {exc}", file=sys.stderr)
                return None
            backoff = 0.2 * (2 ** attempt)
            time.sleep(backoff)
            continue

        payload = response.text.strip().lower()
        if payload.startswith("free"):
            return True
        if payload.startswith("occupied"):
            return False

        print(f"Oväntat svar för {domain}: '{payload}'", file=sys.stderr)
        return None

    return None


def write_to_excel(domains: Iterable[str], output_path: Path) -> None:
    try:
        from openpyxl import Workbook
    except ImportError as exc:  # pragma: no cover - beroende installeras externt
        raise SystemExit(
            "Biblioteket 'openpyxl' krävs för att skriva Excel-filer. "
            "Installera det via 'pip install openpyxl'."
        ) from exc

    wb = Workbook()
    ws = wb.active
    ws.title = "available"
    ws.append(["domain"])
    for domain in domains:
        ws.append([domain])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main() -> None:
    args = parse_args()
    alphabet = args.alphabet.lower()
    if args.include_digits:
        alphabet += string.digits
    # Ta bort eventuella dubblerade tecken men behåll ordning
    seen = set()
    alphabet = "".join(ch for ch in alphabet if not (ch in seen or seen.add(ch)))

    base_url = BASE_URLS[args.tld]
    limiter = RateLimiter(args.rate_limit)
    available: list[str] = []

    with requests.Session() as session:
        checked = 0
        start_time = time.monotonic()
        for label in iter_candidates(alphabet, args.length, args.resume_from):
            if args.max_count and checked >= args.max_count:
                break

            limiter.wait()
            result = query_domain(
                session=session,
                base_url=base_url,
                label=label,
                tld=args.tld,
                timeout=args.timeout,
                retries=args.retries,
            )

            checked += 1
            if result:
                available.append(f"{label}.{args.tld}")

            if checked % 500 == 0:
                elapsed = time.monotonic() - start_time
                print(
                    f"Kontrollerat {checked} domäner på {elapsed:.1f} s - "
                    f"{len(available)} lediga hittills",
                    flush=True,
                )

    write_to_excel(available, args.output)
    duration = time.monotonic() - start_time
    print(
        f"Klart! {len(available)} lediga domäner sparades till {args.output}. "
        f"Totalt kontrollerade domäner: {checked} på {duration:.1f} sekunder."
    )


if __name__ == "__main__":
    main()
