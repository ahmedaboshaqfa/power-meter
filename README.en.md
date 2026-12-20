# Power Meter

[العربية](README.md)

A small Windows app that shows how many watts your PC is drawing and what it costs you per day and month. It starts with Windows and sits next to the clock.

**[Download the latest release](../../releases/latest)**

<p align="center"><img src="docs/img/meter-en.png" width="320" alt="Meter window: today's cost, power now, temperatures and the last 10 days"></p>

The numbers in all pictures are examples.

## What it shows

- Today's cost and the live draw in watts, split into CPU, GPU, parts and other
- CPU and GPU temperatures
- Cost of the current session, the last 7 and 10 days, and the month
- A chart of the last 10 days

You set the price per kWh. A new price applies from that moment on, and earlier days keep their cost.

## Daily summary

A page with every day, a comparison with the same period last month, and a forecast for the full month. You can print it or export it as PDF.

<p align="center"><img src="docs/img/report-en.png" width="720" alt="Daily summary with last-month comparison"></p>

### When the power goes out

The meter saves every 10 seconds in a crash-safe way and keeps a backup copy. If the power cuts out suddenly (generator, grid, anything), the log isn't lost, and the meter carries on from the last save when the PC is back. On a desktop PC each cut is recorded: when it went off, when the PC came back and how long it lasted, in the daily summary. If the PC is back within an hour, "This session" carries on where it stopped instead of starting at zero.

Tip: to have the PC start by itself when the power returns, turn on **Restore AC Power Loss → Power On** in the BIOS.

## Game overlay

When you open a fullscreen game, a small strip shows FPS, watts, temperatures, play time and what the session cost. Clicks pass through it.

<p align="center"><img src="docs/img/overlay-en.png" width="436" alt="Game overlay: FPS, watts, temperatures, play time and cost"></p>

You choose its items, opacity, size and position. You can also enter your power supply's wattage and rating for a closer estimate:

<p align="center"><img src="docs/img/options-en.png" width="720" alt="Overlay options and power supply settings"></p>

## Desktop bar and saving mode

A thin bar stays above other windows with the live draw and today's cost. Drag it anywhere.

<p align="center"><img src="docs/img/bar-en.png" width="318" alt="Desktop bar"></p>

Click the leaf to turn on **saving mode**: screen brightness drops to 40% and Windows switches to best power efficiency. Click again to restore everything. It turns off by itself when a game starts.

## Alerts and settings

Get a notification when the daily or monthly cost reaches a limit, or when the draw stays high for a minute. All settings are under the ⚙ button.

<p align="center"><img src="docs/img/settings-en.png" width="680" alt="Settings menu and alerts window"></p>

## On laptops

- The moment you unplug the charger, counting stops and you get a notification, because the power now comes from the battery. Plug it back in and counting resumes, including the charging cost.
- It shows battery health and alerts you at 80% while plugged in.
- It learns the laptop's real draw from the battery, then uses that when you plug in.

The laptop options have not been tested on a real laptop yet. If you find a problem, [open an issue](../../issues).

## Install

<p align="center"><img src="docs/img/setup-en.png" width="420" alt="Installer: language and device type"></p>

1. Download `PowerMeter-Setup.exe` from the [releases page](../../releases/latest).
2. Run it and accept the admin prompt. The app needs admin rights to read the CPU temperature and FPS.
3. Click **English** at the top if needed, pick your device type, then click **Install**.
4. Under ⚙, enter your price per kWh and check the parts list.

The file is not code-signed, so Windows may show a warning first.

The app goes in `C:\Program Files\Power Meter` (only admins can change it). Logs, reports and settings go in the "Power Meter" folder in Documents.

**Update:** the app checks for a new version once a day and notifies you, or you can check yourself under ⚙, then "Check for updates". If there is one, it downloads it and opens the installer, which removes the old version and puts the new one in its place. You choose whether to keep or delete your old logs and reports. Your settings stay. (From version 1.1 on. If you have 1.0, run the new installer over it.)

**Uninstall:** Windows Settings, then Apps.

The installer is built automatically on GitHub from the source published here. See the [code signing policy](CODE_SIGNING.md).

## How accurate is it?

| Part | Where the number comes from |
|---|---|
| CPU (Intel and AMD Ryzen) | The CPU's own sensor |
| NVIDIA or AMD Radeon GPU | The card's sensor |
| Intel GPU | A fixed estimate you can edit |
| Screen | An estimate by model, adjusted for brightness |
| Motherboard, RAM, drives, fans | Estimates you can edit |
| Power supply loss | An estimate from its wattage and rating |

The total is close, but it is not a wall meter reading. To check it, compare it with a plug-in watt meter and adjust the parts.

## Privacy

Your logs stay on your PC. The app goes online in two cases only:
- When it detects parts, it sends the screen or laptop model to the public [ENERGY STAR](https://data.energystar.gov) data to look up its power draw.
- Once a day it asks GitHub for the latest version. Nothing about your PC is sent. You can turn this off under ⚙, then "About".

## Questions

**Do I need extra hardware?** No. It uses the PC's sensors plus estimates.

**Does it measure my whole home?** No, only the PC and its screen.

**Can I change the currency?** Not yet. It shows Israeli shekels (ILS).

**How do I change the language?** Under ⚙, then "Language / اللغة". The meter restarts itself.

**Which Windows versions work?** It has been tested on Windows 11.

## For developers

The app is a single PowerShell 5.1 script (`PowerMeter.ps1`), and the installer is C#. To build:

1. Run `installer-src\fetch-deps.ps1`. It downloads LibreHardwareMonitor, PawnIO and PresentMon from their official GitHub releases and checks each file against a pinned SHA-256.
2. Run `installer-src\build.ps1`.

The installer on the releases page is built by GitHub Actions from this source. See the [code signing policy](CODE_SIGNING.md).

## Rights

© 2026 Eng. Ahmed Abo Shaqfa, phone 0597192134.

Power Meter is open source under the MIT license: you can use, copy, change and share it for free, as long as you keep the copyright line and the license text. See [LICENSE](LICENSE).

The app uses LibreHardwareMonitor, PresentMon and PawnIO. Each keeps its own license, listed in [THIRD-PARTY.txt](THIRD-PARTY.txt).