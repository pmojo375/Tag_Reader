# Tag Reader Tool

A desktop utility (PySide6 + `pycomm3`) for reading tags, arrays, and UDT structures from Allen-Bradley Logix PLCs, inspecting them in a live table or trend chart, and exporting clean **CSV**, **Excel (`.xlsx`)**, or **JSON** files on demand.

Includes a **built-in simulated PLC (Demo Mode)** so you can test every feature offline without hardware.

## Features

- **Named PLC Identities**: Save friendly names for controller IP/CIP paths (e.g., `CompanyX` → `192.168.1.50/2`) via **Identities...** or **File → Manage PLC Identities...**.
- **Read-First Workflow**: **Read** (or **Enter**) loads tags into the preview table without writing any file. Switch **Layout** or **Round Floats** live after reading, then click **Export** (`Ctrl+S`) when ready — or use **Read & Export** (`Ctrl+Shift+Enter`) to do both in one step.
- **Timestamped Polling & Pop-Out Live Chart**: Poll on an interval to append timestamped rows to the **Table** tab (kept in memory until **Export**, with optional **Auto-save CSV**). Enable **Live Chart** to plot numeric and boolean tags on the **Live Chart** tab — complete with a searchable tag selector for UDTs / multi-tag reads and **Pop Out** / **Dock Back** support for multi-monitor setups.
- **Smart Multi-Index Array Control**: Read a nested child array (`Stations[3].PressA_Force[0]{11}`), expand both parent and child dimensions using inline syntax (`Stations[0]{5}.PressA_Force[0]{11}`) or trailing shorthand (`Stations[0].PressA_Force[0]{5}{11}`), keep an explicit outer index (`Stations[3]{1}.PressA_Force[0]{10}`), or use `{*}` wildcards to pull full array lengths automatically.
- **Built-in Demo PLC**: Toggle **Demo PLC** (or connect to `sim://demo`) to test tag browsing, nested UDT arrays, 2D arrays, UTF-8 strings, leading-zero barcodes, float rounding, polling, charting, and error flows (`sim://offline`, `sim://slow`, `sim://slowtags`).
- **Tag Browser & Autocomplete**: Browse controller- and program-scoped tags, inspect UDT members and array sizes, and insert single, child-only, or parent × child queries in one click.
- **Connection Reuse & Multi-Tag Batching**: Reuses the `LogixDriver` session across reads for faster round-trips and packs multiple queries into batched requests. Use the **Multi-Tag** button for pasting vertical multi-line lists or separate tags with `;`.
- **Flexible Exports**:
  - Layouts: **Wide**, **Compact Wide**, and **Multi-Index (Long)**
  - Formats: **CSV (UTF-8-SIG)**, **Excel (`.xlsx`)** (preserves leading zeros), and **JSON**
  - Optional float rounding, synchronized `_raw.csv` companion files, and optional timestamped filenames.
- **Modern Native Theme**: Built-in Qt 6 Fusion **Dark**, **Light**, and **System** themes (synced to both UI and Live Chart).

## Installation

```bash
pip install -r requirements.txt
```

For development (testing & packaging):

```bash
pip install -r requirements-dev.txt
```

## Running & Testing Offline (Demo PLC)

Launch the app:

```bash
python tag_reader.py
```

To test with no physical PLC:
1. Check **Demo PLC** in the **PLC Connection** panel (or enter `sim://demo`, or save an identity like `DemoLine → sim://demo`).
2. Click **Connect**, then **Browse Tags...** to explore the simulated tags (including `Stations[12]`, `Program:Sta30.Conveyor_DataHistory[50]`, `PalletGrid[4,5]`, and `RestrictedTag`).
3. Or open **Help → Load Demo Example** to load pre-built sample queries covering every layout and syntax mode.
4. Click **Read** (or press **Enter**) to inspect in the **Table** tab without writing any files; switch **Layout** to preview Wide / Compact Wide / Multi-Index (Long), then click **Export** when ready.
5. Click **Start Polling** (e.g. `ActiveRecipe; LineSpeed; PartCount; MachineRunning`) to watch timestamped rows accumulate in **Table** and trend lines plot on **Live Chart** (click **Pop Out** to test the detached chart window).
   - Use `sim://offline` to test unreachable PLC error handling.
   - Use `sim://slow` to test cancelling an active connection.
   - Use `sim://slowtags` to test the tag-list upload progress display and Cancel.

## Tag Query Syntax Examples

| Query | Meaning |
| --- | --- |
| `Stations[3].PressA_Force[0]{11}` | Child array only → 11 rows (`index` 0..10) |
| `Stations[3]{1}.PressA_Force[0]{10}` | Keep outer index `3` in Wide/Compact, or `(Stations_index, PressA_Force_index)` rows in Long |
| `Stations[0]{5}.PressA_Force[0]{11}` | Inline multi-index → 5 batched PLC requests (not 55) |
| `Stations[0].PressA_Force[0]{5}{11}` | Trailing `{y}{z}` shorthand (same as inline above) |
| `Stations[0]{*}.Steps[0]{*}` | `{*}` wildcards resolved from PLC tag metadata |
| `Program:Sta30.Conveyor_DataHistory[0]{10}` | Program-scoped UDT array |
| `PalletGrid[1,0]{8}` | 2D array slice with exact `[row,col]` coordinates |
| `Stations[0]{6}.PartID; Stations[0]{6}.Status` | Multi-tag batch (semicolon or newline separated in **Multi-Tag** mode) |

## Running Tests

```bash
QT_QPA_PLATFORM=offscreen python -m pytest -v
```

## Building a Standalone Executable

```bash
pyinstaller tag_reader.spec
```
