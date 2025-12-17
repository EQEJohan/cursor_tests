## Overview

This repo contains a Python script (`check_three_letter_se_domains.py`) that checks which domain names are available via the IIS “Free” API and saves the available domains to an Excel file.

- **Supported TLDs**: `.se`, `.nu`
- **Default behavior**: checks all 3-letter combinations (`aaa` → `zzz`) for `.se`
- **Output**: an `.xlsx` file with one domain per row

## macOS setup (assume nothing installed)

### Install Xcode Command Line Tools (for git/build prerequisites)

```bash
xcode-select --install
```

### Install Homebrew

```bash
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
```

Then ensure `brew` is on your `PATH` (Homebrew prints the exact command for your Mac). Commonly:

```bash
echo 'eval "$(/opt/homebrew/bin/brew shellenv)"' >> ~/.zprofile
eval "$(/opt/homebrew/bin/brew shellenv)"
```

### Install Git + Python

```bash
brew install git python
```

Verify:

```bash
git --version
python3 --version
```

## Get the code

Clone the repo and enter it:

```bash
git clone https://github.com/EQEJohan/cursor_tests.git
cd cursor_tests
```

## Install Python dependencies (recommended: virtual environment)

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install requests openpyxl
```

## Run the script

Basic run (checks all 3-letter `.se` domains and writes an Excel file):

```bash
python check_three_letter_se_domains.py
```

The default output file is:

- **`available-three-letter-se.xlsx`**

### Useful options

- **Change TLD** (`se` or `nu`):

```bash
python check_three_letter_se_domains.py --tld nu --output available-three-letter-nu.xlsx
```

- **Test with a smaller sample** (don’t run the full 17,576 checks):

```bash
python check_three_letter_se_domains.py --max-count 2000
```

- **Resume from a prefix** (skip everything alphabetically before, e.g. after an interruption):

```bash
python check_three_letter_se_domains.py --resume-from naa
```

- **Include digits** in the alphabet:

```bash
python check_three_letter_se_domains.py --include-digits
```

- **Adjust rate limit / retries / timeout**:

```bash
python check_three_letter_se_domains.py --rate-limit 20 --retries 3 --timeout 10
```

## Notes

- **Network/API behavior**: the script queries the IIS “Free” API over HTTP and interprets responses beginning with `free` or `occupied`. Unexpected responses and network failures are printed to stderr.
- **Excel writing**: if `openpyxl` is missing, the script exits with an install hint (`pip install openpyxl`).
