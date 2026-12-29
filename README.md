
# Outlook TIXI Reminder Tool (`v0.0.8`)

An Outlook VBA macro tool that streamlines adding, sorting, and completing `TIXI` follow-up reminders directly inside emails, with automatic Hong Kong public holiday validation, inline colorful calendar buttons, and reminder bot CC management.

---

## Key Features

- **Structured Reminder Entry (`UserForm7`)**: Add up to 10 reminder rows per email, each containing a **Date (`Rdate`)**, **Staff (`Staff`)**, optional **Prefix (`Quote` / `Recap`)**, and **Remark (`Remark`)**.
- **Inline Colorful Calendar Buttons & Interactive Date Picker (`CalPickerForm`)**:
  - Every date input (`Rdate_1`–`Rdate_10`) features a clickable **24×24 colorful calendar icon button** on its right edge (rendered in memory via GDI with zero external files), plus double-click support on the textbox itself.
  - Highlights weekends and **Hong Kong public holidays** (fetched live from [1823.gov.hk](https://1823.gov.hk) with fast timeouts and offline fallback) in red and blocks selecting non-working or past dates.
  - Includes a **`1 week later`** shortcut button that automatically advances past weekends and public holidays to the next valid working day.
- **Chinese IME & Cross-Codepage Safety**:
  - Automatically switches `Rdate_1`–`Rdate_10` to half-width alphanumeric IME mode (`fmIMEModeOff`) and normalizes full-width numbers/punctuation (`０`–`９`, `／`, `：`, `Ｒ`) via Unicode `ChrW()`.
  - Detects both English and Traditional/Simplified Chinese Outlook reply headers so historical `TIXI` lines in quoted email threads are never overwritten.
- **Smart Email Body Sync**:
  - Automatically parses existing `TIXI` lines at the top of an email when opened, sorts entries chronologically, and writes them back in **Bold 16pt** font (`TIXI R<M>/<D>[/<YYYY>] | <Staff> | <Remark>`, with the date highlighted in yellow and red text) via `WordEditor` without disturbing reply threads or signatures.
  - Supports both pop-out Inspector windows (Office 2010–2024) and Reading Pane inline replies (Office 2013–2024).
- **Automatic Bot CC**: Automatically adds `reminderbot@longshore.com.hk` to `CC` (and moves it from `To`/`BCC` to `CC` if needed).
- **Staff Autocomplete & History Manager (`StaffHistoryDeleteForm`)**: Remembers up to 20 previously entered staff names (case-sensitive, most-recently-used order) in the Windows Registry (`HKCU\Software\VB and VBA Program Settings\TIXI_Reminder\StaffHistory\StaffHistoryList`) with two-tier autocomplete and a single-select delete dialog.
- **One-Click Completion (`CloseTIXI`)**: Inserts **`TIXI Done`** (Bold, 16pt) at the cursor position in an open reply/draft (or prepends it to a selected draft) and saves the email.

---

## Project Structure

```text
├── ThisOutlookSession.cls             # Startup hook & holiday cache preloader
├── client.bas                         # Core entry points (Rdate_Reg, CloseTIXI), Win32 menus & HK holiday cache
├── UserForm7.frm / .frx               # Main 10-row reminder form, GDI calendar icon renderer, Registry staff I/O, date parser & WordEditor writer
├── CalPickerForm.frm / .frx           # Custom modeless calendar popup with HK holiday highlighting
├── clsCalDay.cls                      # Click & hover event handler for CalPickerForm day cells
├── clsRdateCalBtn.cls                 # Click & hover event handler for Rdate_1..10 right-edge calendar icon buttons
├── clsRemarkContextMenu.cls           # Right-click Copy/Paste context menu handler for Remark fields
└── StaffHistoryDeleteForm.frm / .frx  # Dialog to select and remove saved staff names from Registry history
```

---

## System Requirements

- **OS**: Windows 7, Windows 8/8.1, Windows 10, or Windows 11 (32-bit or 64-bit)
- **Office**: 32-bit or 64-bit Microsoft Outlook Desktop (Office 2010, 2013, 2016, 2019, 2021, or 2024 LTSC / M365 Classic Outlook)
  - *Note: New Outlook for Windows (web-based) does not support VBA macros.*
- **Network**: Optional internet access to `www.1823.gov.hk` for automatic Hong Kong public holiday updates.

---

## Installation & Deployment

1. Open Classic Outlook and press **`Alt + F11`** to open the VBA Editor.
2. Expand **`Project1 (VbaProject.OTM)`**:
   - Paste the contents of `ThisOutlookSession.cls` into **`ThisOutlookSession`**.
   - Import (`File` -> `Import File...`) the remaining modules:
     - `client.bas`
     - `UserForm7.frm` (ensure `UserForm7.frx` is in the same folder during import)
     - `CalPickerForm.frm` (ensure `CalPickerForm.frx` is in the same folder during import)
     - `StaffHistoryDeleteForm.frm` (ensure `StaffHistoryDeleteForm.frx` is in the same folder during import)
     - `clsCalDay.cls`
     - `clsRdateCalBtn.cls`
     - `clsRemarkContextMenu.cls`
3. Verify VBA References (`Tools` -> `References...`):
   - `Visual Basic For Applications`
   - `Microsoft Outlook xx.0 Object Library`
   - `OLE Automation`
   - `Microsoft Forms 2.0 Object Library`
4. Click **`Debug` -> `Compile VBAProject`**, save (`Ctrl + S`), and restart Outlook.
5. *(Recommended)* Bind **`client.Rdate_Reg`** and **`client.CloseTIXI`** to custom buttons on the Outlook Quick Access Toolbar (QAT) or Ribbon for one-click access.

---

## Usage

1. **Create or Open an Email / Reply**:
   - In Outlook 2013–2024, click **Reply / Reply All / Forward** in the Reading Pane or open an Inspector window.
   - In Outlook 2010, pop out the draft/reply into a separate Inspector window.
2. **Launch TIXI Form**: Run `client.Rdate_Reg` (via your QAT/Ribbon button).
3. **Enter Reminders**:
   - Click the **colorful calendar icon** at the right edge of `Rdate_1`–`Rdate_10` (or double-click the textbox) to pick a valid working day, or type `M/D` (e.g., `12/25`).
   - Type or select a **Staff** name (if left blank, defaults to your primary Outlook sender name), optionally select a **Prefix** (`Quote` -> `QT-` or `Recap` -> `RECAP-`), and enter a **Remark** (right-click any Remark box for `Copy`/`Paste`).
4. **Apply**: Click **OK**. The tool saves entered staff names to Registry history, sorts all entries chronologically, writes `TIXI R<M>/<D>[/<YYYY>] | <Staff> | <Remark>` to the top of the email body, and ensures `reminderbot@longshore.com.hk` is in `CC`.
5. **Complete a Reminder**: Place your cursor in the email reply/draft (or select a draft in the message list) and run `client.CloseTIXI` to insert **`TIXI Done`**.

---

## Changelog

- **`v0.0.8`**: Fixed duplicate variable declarations and form unload order in `UserForm7` so `SaveAllStaffToHistory` reliably saves staff entries to the Windows Registry before the form closes.
