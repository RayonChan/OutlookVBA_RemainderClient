# TIXI Outlook VBA Reminder Tool — Technical Documentation (`v0.0.7`)

## 1. System Overview & Architecture

The **TIXI Reminder Tool** (`v0.0.7`, updated `20261211`) is a VBA 7 add-in/macro suite designed for **32-bit and 64-bit Microsoft Outlook Desktop (Office 2010–2024)** across **Windows 7 through Windows 11**. It standardizes follow-up tracking by embedding structured, chronologically sorted reminder lines at the top of emails, validating dates against weekends and Hong Kong public holidays, providing inline colorful calendar buttons, and automating CC notifications to `reminderbot@longshore.com.hk`.

### Module Dependency Diagram

```text
ThisOutlookSession.cls
  └── client.bas (Global State, Win32 APIs, Holiday & Staff Persistence)
        ├── ShowTIXIForm() ──► UserForm7.frm
        │                        ├── clsRdateCalBtn.cls (Rdate_1..10 right-edge calendar icon buttons)
        │                        ├── clsRemarkContextMenu.cls ──► client.ShowRemarkContextMenu()
        │                        ├── OpenCalendarForField() ──► CalPickerForm.frm
        │                        │                                └── clsCalDay.cls (42 day cells)
        │                        └── lblDeletePerson_Click() ───► StaffHistoryDeleteForm.frm
        └── CloseTIXI()
```

---

## 2. Module-by-Module Specification

### 2.1 `ThisOutlookSession.cls`

- **`Application_Startup()`**: Entry point executed when Outlook launches. Calls `client.InitializeEvents` and preloads the Hong Kong public holiday cache via `client.LoadPublicHolidays`.
- **`m_Inspectors_NewInspector(ByVal Inspector As Outlook.Inspector)`**: Event listener reserved for Inspector window lifecycle hooks.

### 2.2 `client.bas`

- **Global State & Locking**:
  - `m_version = "v0.0.7"`: Displayed in the `UserForm7` title bar.
  - `m_IsFormOpen As Boolean`: Mutex flag preventing duplicate instances of `UserForm7`.
  - `m_email As Object`: Holds the active `Outlook.MailItem` reference across modeless form interactions.
  - `gPublicHolidays As Collection`: Session-wide cache of HK public holidays keyed by `"YYYYMMDD"`.
- **Entry Points**:
  - `ShowTIXIForm()`: Resolves the target email (active Inspector or Reading Pane `ActiveInlineResponse` on Outlook 2013+), acquires the global lock, and launches `UserForm7` modelessly (`vbModeless`).
  - `CloseTIXI()`: Opens the target email (or uses the active Inspector/inline editor) and inserts **`TIXI Done`** (Bold, 16pt) at the very top of the body.
- **External Data & Storage**:
  - `LoadPublicHolidays()`: Queries `https://1823.gov.hk` via `WinHttp.WinHttpRequest.5.1` and extracts `"dtstart":["YYYYMMDD"]` entries with `VBScript.RegExp`.
  - `LoadStaffHistory()` / `SaveStaffHistory()`: Reads/writes UTF-8/ANSI staff lists at `%APPDATA%\TIXI\staff_history.txt`.
- **Win32 Context Menu & Window Parenting**:
  - `ShowRemarkContextMenu(targetTextBox)`: Builds a native Win32 popup menu (`CreatePopupMenu`, `AppendMenu`, `TrackPopupMenu`) supporting Cut, Copy, and Paste for `Remark_1`–`Remark_10`.
  - `SetWindowLongPtr`: Declared with `#If Win64` conditional compilation (`SetWindowLongPtrA` on 64-bit Office; `SetWindowLongA` on 32-bit Office).

### 2.3 `UserForm7.frm` & `UserForm7.frx`

- **UI Layout**: 10-row grid (`Rdate_1..10`, `Staff_1..10`, `Remark_1..10`), clickable right-edge calendar icon buttons (`CalBtn_1..10`), `Delete Person` link (`lblDeletePerson`), and `OK` / `Cancel` buttons.
- **In-Memory Colorful Calendar Icon Renderer (`CreateCalendarIconPicture`)**:
  - Uses `PtrSafe` GDI APIs (`CreateDIBSection`, `OleCreatePictureIndirect`, `RtlMoveMemory`) to generate a 20×20 32-bit `StdPicture` bitmap in memory (red header bar, dark border, binding rings, white body, and 4×3 date grid).
  - Bound to `CalBtn_1..10` by `InitRdateCalendarIcons` with zero external image dependencies and consistent rendering across Windows 7–11 and 32/64-bit Office 2010–2024.
- **Email Body Parsing (`ReadTIXIEntriesFromEmail`)**:
  - Reads paragraphs from `WordEditor` (or plain-text `Body` fallback) down to the first quoted reply/forward boundary (`IsQuotedHistoryStart`).
  - Extracts lines starting with `TIXI` (case-insensitive) into the 10 form rows and normalizes dates via `NormalizeTIXIDate`.
- **Date Normalization & Validation**:
  - `CleanDateString(rawText)`: Strips leading `R`/`r`, normalizes Chinese IME full-width characters (`Ｒ`/`ｒ`, `／`, `－`, `：`, `　`) and full-width digits (`０`–`９`) via `ChrW()`, and converts `-` or `.` separators to `/`.
  - `ParseDateExplicit(cleanText)`: Parses `M/D` or `M/D/YYYY` using `DateSerial(y, m, d)` so system `D/M/Y` vs `M/D/Y` regional settings never swap month and day.
  - `IsValidRdate(rawText)`: Ensures valid calendar date, `>= Date`, not Saturday/Sunday, and not in `client.IsPublicHoliday`.
- **WordEditor Output (`AddAllEntriesToCurrentEmail`)**:
  - Clears existing top-level `TIXI` paragraphs (`ClearTIXILinesFromEmail`) without touching quoted reply history (`IsQuotedHistoryText`).
  - Sorts valid rows ascending by date (`SortRRecArrayByDate`) and inserts them at `Range(0, 0)` in **Bold, 16pt** font.
  - Calls `HandleCCReminderAddress` to ensure `reminderbot@longshore.com.hk` is in `olCC`.

### 2.4 `CalPickerForm.frm`, `CalPickerForm.frx`, `clsCalDay.cls` & `clsRdateCalBtn.cls`

- **`clsRdateCalBtn.cls`**: Binds `Click` and `MouseMove` events for `CalBtn_1..10` on `UserForm7`, invoking `UserForm7.OpenCalendarForField FieldNumber` on single-click.
- **`CalPickerForm.frm`**: Dynamically builds a 6×7 calendar matrix (`BuildForm`), renders month grids (`RenderMonth`), disables past dates, weekends, and HK holidays, and provides a `1 week later` button (`mLnkWeek_Click`) that advances past non-working days.
- **`clsCalDay.cls`**: Binds `Click` and `MouseMove` events for each of the 42 day `Label` controls in `CalPickerForm`.

### 2.5 `StaffHistoryDeleteForm.frm` & `StaffHistoryDeleteForm.frx`

- Displays all saved staff names from `client.LoadStaffHistory()` in a multi-select `ListBox` with live keyword filtering (`txtSearch_Change`) and persists deletions back via `client.SaveStaffHistory`.

---

## 3. Compatibility & Deployment Notes

| Requirement | Implementation Detail |
| :--- | :--- |
| **OS Compatibility** | Supported on **Windows 7, Windows 8/8.1, Windows 10, and Windows 11**. In-memory GDI bitmap icons avoid missing Unicode emoji glyphs on Windows 7. |
| **32/64-Bit Office 2010–2024** | All Win32/GDI API calls use `Declare PtrSafe` and `LongPtr` types for VBA 7. `SetWindowLongPtr` uses `#If Win64` conditional compilation (`SetWindowLongPtrA` on 64-bit Office; `SetWindowLongA` on 32-bit Office) to prevent `user32.dll` entry point errors. |
| **Office 2010 vs. 2013–2024** | Office 2010 (v14) does not support Reading Pane inline responses; `client.TryGetActiveInlineReply` checks `outlookMajor < 15` and prompts the user to pop out an Inspector window. |
| **New Outlook (2024+)** | Web-based "New Outlook for Windows" does not support VBA (`VbaProject.OTM`). Users must run Classic Outlook Desktop. |
| **Window Z-Order** | Modeless UserForms (`UserForm7` and `CalPickerForm`) are parented to their owner HWNDs via `SetWindowLongPtr(..., GWLP_HWNDPARENT, ...)` so popups never fall behind Outlook windows. |
| **Codepage & IME Safety** | All non-ASCII characters (Chinese Outlook headers and full-width IME characters) are encoded using `ChrW(&H...)` so `.frm`/`.bas` exports remain intact across English, Traditional Chinese, and Simplified Chinese systems. |
