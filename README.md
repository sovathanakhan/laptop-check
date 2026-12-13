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
