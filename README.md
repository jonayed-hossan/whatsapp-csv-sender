# WhatsApp CSV/XLS Sender

Lightweight CLI that reads `number,message` rows from a CSV, XLS, or XLSX file and sends them via WhatsApp Web Designed for Windows/macOS/Linux environments.

## ⚠️ Important
- This script automates the consumer version of WhatsApp Web. Use sparingly and only with fully opted-in recipients; Meta can still block accounts that look automated.
- Keep WhatsApp Desktop/Web open and logged into the target account before running the CLI.

## Requirements
- Python 3.9+
- Google Chrome (or Chromium-based browser) installed and usable by `pywhatkit`
- Dependencies:
  ```bash
  pip install pywhatkit openpyxl "xlrd<2.0" colorama
  ```
  - `openpyxl` is required only for `.xlsx`
  - `xlrd<2.0` is required only for legacy `.xls`
  - `colorama` improves Windows console output (optional)

## Usage
```bash
python csv_whatsapp_sender.py contacts.csv --wait 25 --gap 60
python csv_whatsapp_sender.py contacts.xlsx --dry-run
```

Arguments:
- `input_path`: CSV/XLS/XLSX file containing headers `number,message` (case-insensitive).
- `--wait`: Seconds pywhatkit waits before typing the message (default 20).
- `--gap`: Seconds to sleep between recipients to mimic human cadence (default 60).
- `--dry-run`: Parse the file and log each row without sending anything.

## Input format
`number` must include the country code with a leading `+`. Example CSV:

```csv
number,message
+15551234567,"Hi Alice, this is a reminder for tomorrow."
+919876543210,Payment received. Thank you!
```

For Excel files, place the same headers in the first row of the first sheet.

## Tips for safer sending
1. Keep batches small and personalized.
2. Increase `--gap` well beyond 60 seconds for large lists.
3. Monitor WhatsApp for any unusual warnings; stop immediately if prompted.
4. Prefer the official WhatsApp Business Platform for high-volume or transactional messaging.
