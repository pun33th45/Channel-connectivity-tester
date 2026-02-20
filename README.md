# Channel Connectivity Tester

A Windows desktop application built during an internship at **Proxim Wireless** to automate channel connectivity testing across all Proxim device families (NGP, SX1, SX3, and others).

Manual testing of wireless channels was slow, error-prone, and impractical at scale. This tool replaces that process with a fully automated, backend-driven pipeline that can test 100–200 channels in a single run with no human intervention.

---

## Problem Statement

Proxim wireless devices operate across many radio channels. Verifying that each channel is correctly configured and reachable requires:

- Logging into the Base Station Unit (BSU) via Telnet
- Changing the channel configuration
- Waiting for the radio to restart
- Waiting for Subscriber Units (SUs) to re-associate
- Running a ping test to confirm end-to-end connectivity

Doing this manually for even 10 channels is tedious and takes hours. Doing it for 100+ channels across a fleet of devices is practically impossible without automation. Mistakes in manual testing — wrong channel set, missed steps, misread output — are common and costly.

---

## Solution Overview

The Channel Connectivity Tester automates the entire channel test workflow through a single Windows `.exe` with a clean graphical interface.

- Connects to the BSU via Telnet and logs in automatically
- Discovers all available channels directly from the device — no manual input required
- Iterates through selected channels, configuring each one, waiting for stabilization, and running a ping test
- Reports PASS or FAIL per channel and exports results to Excel
- Supports re-testing only failed channels without losing existing PASS results
- Works across all Proxim device families using adaptive command handling

All execution is backend-only. No OS command windows, no manual steps, no configuration files needed.

---

## Key Features

### Connectivity & Login
- Universal Telnet login compatible with all Proxim devices (NGP, SX1, SX3, and others)
- Session reuse across operations — no duplicate connections
- Automatic session health checks with reconnect retry (up to 3 attempts)

### Channel Management
- **Auto Channel Discovery** — reads available channels directly from the device CLI
- **Set Channel** — configures a specific channel on the BSU with confirmation
- **Channel checkbox selection** — choose which channels to include in a diagnostic run

### Diagnostics
- **Run Diagnostics** — fully automated multi-channel test loop:
  - Configure channel on BSU
  - 15-second radio restart grace period
  - 25-second SU stabilization wait
  - Up to 7 ping attempts per channel (12-second gaps between retries)
  - PASS / FAIL verdict per channel
- **Recheck Failed Channels** — re-runs only failed channels after a completed run; preserves all PASS results
- Handles 100–200 channels in a single run; stable for hours of continuous testing

### Ping Test
- **Backend-only ping** — runs entirely over the device's CLI; no OS pop-up windows
- **User-defined duration** — set ping duration from 5 to 300 seconds
- Live scrolling output streamed to the UI during the test
- PASS / FAIL verdict appended after completion

### Results & Export
- Color-coded result cards: green for PASS, red for FAIL
- Summary banner after each run (total channels, pass count, fail count)
- **Export to Excel** — one-click `.xlsx` export with channel, result, and timestamp columns

### Stability
- `RunGuard` RAII pattern — running flags reset automatically on thread panic
- 64 KB output buffer cap prevents memory issues during long runs
- 3-second inter-channel cooldown; 5-second backoff on failure
- Designed for multi-hour unattended operation

---

## How It Works

```
1. Login
   └── Enter BSU IP address, username, and password
       └── Application establishes a Telnet session

2. Discover Channels
   └── Application reads available channels from the device
       └── Channels appear as checkboxes — select all or a subset

3. Run Diagnostics
   └── For each selected channel:
       ├── Set channel on BSU
       ├── Wait 15s for radio to restart
       ├── Wait 25s for SUs to re-associate
       └── Ping SU up to 7 times → record PASS or FAIL

4. Review Results
   └── Color-coded cards show PASS / FAIL per channel
       └── Summary banner shows overall pass rate

5. Recheck Failures (optional)
   └── Click "Recheck Failed Channels"
       └── Only failed channels are re-tested; PASS results are preserved

6. Export
   └── Click "Export to Excel" → save .xlsx report
```

---

## Technologies Used

| Category | Details |
|---|---|
| Language | Rust (2021 edition) |
| GUI Framework | egui 0.24 / eframe 0.24 |
| Networking | Telnet (raw TCP, custom session management) |
| Protocol | Device CLI over Telnet — no SNMP, no REST API |
| Export | rust_xlsxwriter — Excel `.xlsx` generation |
| File Dialog | rfd — native Windows file save dialog |
| Platform | Windows (x86_64), distributed as a standalone `.exe` |

---

## How to Run

No installation required. The application is distributed as a single standalone executable.

1. Download `ChannelConnectivityTester.exe`
2. Double-click to launch — no installer, no dependencies
3. Enter the BSU's IP address, username, and password
4. Click **Connect**
5. Select channels to test
6. Click **Run Diagnostics** to start automated testing
7. When complete, click **Export to Excel** to save results

**Requirements:**
- Windows 10 or Windows 11
- Network access to the Proxim BSU (Telnet port 23)
- Valid device login credentials

---

## Test Coverage

| Device Family | Tested |
|---|---|
| Proxim NGP | Yes |
| Proxim SX1 | Yes |
| Proxim SX3 | Yes |

**Diagnostic run scale tested:** Up to 200 channels in a single session

**Longest continuous run:** Multiple hours without crash or session failure

The application includes device-family-aware command handling to account for CLI differences between NGP, SX1, and SX3 device families. Error detection is narrowed to avoid false-positive failures on device-specific output formats.

---

## Internship Learning Outcomes

**Networking & Protocols**
- Learned how Telnet sessions work at the TCP level — framing, timeouts, session state
- Understood real-world challenges of CLI-driven automation: timing, prompt detection, partial reads
- Gained hands-on experience with wireless networking concepts: channel configuration, radio restart cycles, SU association

**Systems Programming in Rust**
- Built a multi-threaded desktop application using Rust and egui
- Applied ownership and borrowing concepts in a practical, non-trivial codebase
- Implemented RAII patterns (`RunGuard`) for safe concurrent state management
- Used `Arc<Mutex<>>` for shared state across background threads and the UI thread

**Real-World Engineering Problem Solving**
- Diagnosed and fixed a critical session conflict bug (duplicate Telnet connections) causing OS windows to pop up
- Identified root cause of SX1/SX3 false-failure issues and resolved through targeted error-detection narrowing and timing adjustments
- Designed a recheck architecture that preserves prior results across multiple diagnostic passes

**Product Thinking**
- Translated an internal manual process into a usable desktop product
- Iterated on UI/UX based on direct feedback (fixed growing ping window, added duration control, added recheck button)
- Delivered production-ready documentation and test reports alongside the application

---

## Future Enhancements

- **Parallel device testing** — run diagnostics on multiple BSUs simultaneously
- **Result visualization** — charts showing pass rates per channel range or frequency band
- **Scheduled runs** — run diagnostics automatically at set intervals (overnight testing)
- **SSH support** — extend session management to support SSH-capable devices
- **Advanced analytics** — trend tracking across multiple runs to identify flaky channels

---

## Project Structure

```
telnet_client/
├── src/
│   └── main.rs                  # Entire application — UI, networking, diagnostics
├── Cargo.toml                   # Rust dependencies and build config
├── gen_docs.py                  # Documentation generator (python-docx)
├── Channel_Connectivity_Tester_Documentation.docx
├── Channel_Connectivity_Tester_Test_Report.docx
└── README.md
```

---

## Author

Internship project developed for **Proxim Wireless**.

Built with Rust, egui, and a lot of Telnet debugging.
