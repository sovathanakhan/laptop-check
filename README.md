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

The whole test runs automatically: nobody has to answer questions while it runs. If no mode is chosen within 10 seconds, it starts **[2] PRO**.

| Mode | What runs |
|---|---|
| 1 Buy check | Automatic hardware inspection (battery + charger, SSD, devices, Windows, BIOS, 60 s stress + throttling + temperature) |
| 2 PRO | Buy check + Excel + Big Data + design/video/gaming profile |
| 3 Excel | Real Excel test + Big Data |
| 4 Performance | GPU class, SSD/RAM speed, ratings for each kind of work |

To pick the mode ahead of time, set it before the command: `$Mode=1; irm https://tinyurl.com/sovcheck | iex`

**Excel test:** uses 1,048,576 rows (the Excel maximum). The number of columns is chosen automatically to fit the RAM. It measures how long it takes to generate the data, paste values, run SUM, run VLOOKUP, sort, filter and save, and how much RAM Excel uses.

**Big Data:** 1,100,000 rows × 16,000 columns (17.6 billion values), streamed the way Power Query or Power BI process data (sort, lookup, group and SUM), with a 120-second limit.

You still need to look at the screen, keyboard keys, hinges and case yourself. The report reminds you to.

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
