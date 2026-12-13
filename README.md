# Laptop Check Pro

A tool for checking used laptops before you buy them. It works on Windows 10 and 11. When the checks finish, it writes a short report in Khmer.

ឧបករណ៍ពិនិត្យ Laptop មួយទឹក មុនសម្រេចចិត្តទិញ។ ពេលពិនិត្យចប់ វាបង្កើតរបាយការណ៍សង្ខេបជាភាសាខ្មែរ។

## How to run / របៀបប្រើ

1. Right-click **Start**, then choose **Terminal (Admin)** or **Windows PowerShell (Admin)**.
2. Paste this command and press Enter:

```powershell
irm https://raw.githubusercontent.com/sovathanakhan/laptop-check/main/Laptop_Check_Pro.ps1 | iex
```

To have the report sent to Telegram, run this instead:

```powershell
$TelegramBotToken='YOUR_TOKEN'; $TelegramChatId='YOUR_CHAT_ID'; irm https://raw.githubusercontent.com/sovathanakhan/laptop-check/main/Laptop_Check_Pro.ps1 | iex
```

Without internet, run `Laptop_Check_Pro.bat` from a USB stick.

## Test modes / ជម្រើសតេស្ត

| Mode | What runs |
|---|---|
| 1 Buy check | The full 9-step inspection |
| 2 PRO | Buy check + Excel big-data test + 1.5M-row engine test + design/video/gaming profile |
| 3 Excel | Real Excel test (up to 1,048,576 rows) + 1.5M-row Power Query-style test |
| 4 Performance | GPU class, SSD/RAM speed (WinSAT), and ratings for each kind of work |

**Excel test levels:** 100k×20 · 500k×20 · 1,048,576×20 · 1,048,576×50 · custom.
Each level times generating the data, pasting values, a SUM on every row, VLOOKUP ×5000, sort, filter and saving as .xlsx, and measures how much RAM Excel uses.
Excel's limit is 1,048,576 rows × 16,384 columns. Use the Big-Data test for more rows than that.

**Performance profile:** rates the laptop for Office, Photo, Graphic design, Video 1080p/4K, 3D/CAD, IT/Dev, light games, AAA games and streaming (🟢 smooth / 🟠 works with lower settings / 🔴 not recommended).

## What it checks / អ្វីដែលវាពិនិត្យ

| # | Check | How |
|---|---|---|
| 1 | Model, serial, CPU, RAM | Automatic |
| 2 | Battery health % and cycle count | Automatic |
| 3 | SSD health and wear | Automatic |
| 4 | Screen, Wi-Fi, Bluetooth, camera, audio, drivers | Automatic |
| 5 | Windows activation, company lock, Excel 64-bit | Automatic |
| 6 | BIOS password (Lenovo) | Automatic |
| 7 | 60-second CPU stress and heat test, with a score | Guided |
| 8 | Screen pixels, keyboard, backlight, touchpad, speakers, camera, ports | Guided |
| 9 | Hinges and case | Guided |

## Output / លទ្ធផល

The results are saved in a folder on the Desktop named `Laptop_Check_<date>`:

- `REPORT.html`: a summary in Khmer, followed by every result
- `SUMMARY.txt`: the short summary, which is also copied to the clipboard so you can paste it into Telegram or Claude
- `report.csv`, `battery-report.html`

Each result is marked 🟢 PASS = good · 🟠 WARN = check this, or ask for a lower price · 🔴 FAIL = don't buy
