# DEM Tracker - Device Engagement Metrics Test Results Tracker

A Flask-based web application for tracking device engagement metrics, test results, and OTA release sign-offs across multiple device categories.

## Features

- Track test results for 1P Devices, 3P FTV, AUCC OTAs, SMP/FTVe OTAs (FOS/VEGA/AOSP), Tablet OTAs, EReader OTAs, and AMA OTAs
- Filter entries by category, release, execution status, task type, test status, and date range
- Export filtered data to Excel (.xlsx) with formatted headers and hyperlinks
- Generate email reports with copy-to-clipboard functionality
- Auto-linkify Jira bug IDs and t.corp IDs
- File attachments for automation results
- Color-coded status indicators (Green/Yellow/Red/Blocked)

## Setup

### Prerequisites
- Python 3.10+

### Installation

```bash
pip install -r requirements.txt
```

### Run

```bash
python lr_tracker_final.py
```

The app will start at **http://127.0.0.1:5001** and auto-open in your browser.

## Data Storage

Data is stored in a JSON file at `~/Downloads/tracker_data.json`. On first run, the app seeds sample entries for all device categories.

Uploaded attachments are stored in `~/Downloads/tracker_uploads/`.

## Usage

1. **Add Entry** — Click "+ Add Entry" to log a new test result
2. **Edit/Delete** — Use the action buttons on each row
3. **Filter** — Use the filter bar to narrow results by category, device, date range, etc.
4. **Export Excel** — Downloads a formatted .xlsx file with the current filter applied
5. **Email Report** — Generates an HTML report you can copy and paste into Outlook

## Categories

| Category | Description |
|----------|-------------|
| 1P Device | First-party devices (CONFIDENTIAL) |
| 3P FTV | Third-party Fire TV (CONFIDENTIAL) |
| AUCC OTAs | Echo software OTA updates |
| SMP/FTVe OTAs - FOS | Fire OS OTA releases |
| SMP/FTVe OTAs - VEGA | Vega platform OTA releases |
| SMP/FTVe OTAs - AOSP | AOSP OTA releases |
| Tablet OTAs | Tablet OTA updates |
| EReader OTAs | E-reader OTA updates |
| AMA OTAs | AMA OTA updates |

## License

Internal use only.
