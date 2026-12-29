# Agent Context: TIXI Outlook VBA (`VbaProject.OTM` | `v0.0.8`)

## 1. Environment & Dependencies

- **Target**: Classic Outlook Desktop (Office 2010–2024, 32/64-bit) on Windows 7–11. *(New Outlook unsupported; Office 2010 requires popped-out Inspectors—no inline replies).*
- **External**: Fetches HK public holidays from `https://1823.gov.hk` via `WinHttp.WinHttpRequest.5.1` (1–1.5s timeouts, 10-min failure cooldown) + `VBScript.RegExp` (`"dtstart":["YYYYMMDD"]`).
- **Storage**: Staff history (max 20, MRU order, case-sensitive) stored as a tab-delimited value in Registry `HKCU\Software\VB and VBA Program Settings\TIXI_Reminder\StaffHistory\StaffHistoryList` (managed in `UserForm7.frm`).

## 2. Module Map & Dependencies

```text
ThisOutlookSession.cls ──► client.bas (state, locks, Win32 APIs, HK holidays)
  ├── Rdate_Reg() ───────► UserForm7.frm (10-row UI, WordEditor writer, Registry staff I/O, CC bot)
  │                        ├── clsRdateCalBtn.cls (CalBtn_1..10 right-edge icons)
  │                        ├── clsRemarkContextMenu.cls ──► client.ShowRemarkContextMenu()
  │                        ├── OpenCalendarForField() ──► CalPickerForm.frm ──► clsCalDay.cls (42 cells)
  │                        └── btnDelStaff_Click() ───────► StaffHistoryDeleteForm.frm
  └── CloseTIXI() ───────► Inserts "TIXI Done" (Bold 16pt) at cursor (or prepends on selected draft)
```

| Module                                        | Role                                                                                                                                                                                                                                                                                                                             |
| :-------------------------------------------- | :------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **`ThisOutlookSession.cls`**          | `Application_Startup` calls `LoadPublicHolidays` to pre-populate `gPublicHolidays`.                                                                                                                                                                                                                                        |
| **`client.bas`**                      | Holds `m_version="v0.0.8"`, mutex `m_IsFormOpen`, `m_email`, `gPublicHolidays` (`YYYYMMDD` keys). Resolves `ActiveWindow` Inspector vs. `ActiveInlineResponse` (`outlookMajor >= 15`), runs `Rdate_Reg`, `CloseTIXI`, `ForceCloseReminderForm`, and Win32 `Copy`/`Paste` menu (`TrackPopupMenu`).    |
| **`UserForm7.frm/.frx`**              | 10 rows (`Rdate_1..10`, `Staff_1..10`, `Remark_1..10`, `RemarkPrefix_1..10`), GDI 24×24 calendar buttons (`CalBtn_1..10`), date normalization/validation, chronological sort, `WordEditor` writer, CC bot check, two-tier case-preserving staff autocomplete, and Registry history I/O (`SaveAllStaffToHistory`). |
| **`CalPickerForm.frm/.frx`**          | Modeless 6×7 calendar built at runtime (`bg0..41` + `dc0..41` labels for RDP support), 2-year `lstMonth` dropdown, yellow today highlight, blocks past/weekend/HK holidays, `Clear` & `1 week later` links, returns `"MM/DD/YYYY"` via `UserForm7.OnDatePicked` (guarded by `mDone`).                           |
| **`clsCalDay.cls`**                   | `WithEvents` `Click` sink for `bg0..41` (`bgLbl`) and `dc0..41` (`txtLbl`) calling `CalPickerForm.HandleCellClick`.                                                                                                                                                                                                |
| **`clsRdateCalBtn.cls`**              | `WithEvents` sink for `CalBtn_1..10` (`BtnLabel_Click` -> `ParentForm.OpenCalendarForField`, hover highlight `&HE2E8F0`).                                                                                                                                                                                              |
| **`clsRemarkContextMenu.cls`**        | Initialized via `Initialize(targetTextBox)`; `WithEvents` sink on `Remark_1..10` (`MouseUp` `Button=2` -> `Copy`/`Paste` Win32 menu).                                                                                                                                                                              |
| **`StaffHistoryDeleteForm.frm/.frx`** | Modal single-select delete dialog (`BuildControls`) calling `UserForm7.GetStaffHistoryForDeletion` & `UserForm7.RemoveStaffFromHistory`.                                                                                                                                                                                   |

## 3. Core Workflows & Rules

- **Email Output (`Rdate_Reg` -> `UserForm7`)**: Top of body (above quoted history), **Bold 16pt** via `WordEditor`: `TIXI R<M>/<D>[/<YYYY>] | <Staff> | <Remark>` (date highlighted yellow with red font; omits year if current year; supports `QT-` / `RECAP-` prefixes), sorted ascending by date. Empty `Staff` defaults to `GetPrimaryAccountSenderName()`.
- **Close Workflow (`CloseTIXI`)**: Inserts `TIXI Done` (Bold 16pt) at cursor via `WordEditor.Application.Selection` in Inspector/inline reply (or prepends to `HTMLBody`/`Body` on a selected draft in Explorer) and saves.
- **Date Parsing (`UserForm7`)**:
  - `CleanDateString`: Strips `R`/`r`, normalizes Chinese IME full-width chars/digits via `ChrW()`, sets `IMEMode = fmIMEModeOff`.
  - `ParseDateExplicit`: Enforces `M/D[/YY(YY)]` via `DateSerial` (never `CDate`/`IsDate`).
  - `NormalizeTIXIDate`: Rolls yearless `M/D < Date` forward to `Year(Date) + 1`.
  - `IsValidRdate`: Rejects malformed dates, `< Date`, Sat/Sun, and `client.IsPublicHoliday`.
- **Quoted Reply Detection**: `IsQuotedHistoryStart` / `IsQuotedHistoryText` match EN (`From:`, `Sent:`, `Subject:`, `-----Original Message-----`, `>`) and TC/SC headers (`寄件者:`, `發件人:`, `寄件日期:`, `傳送日期:`, `主旨:`, `主題:`) via `ChrW()`.
- **CC Bot**: `HandleCCReminderAddress` enforces `reminderbot@longshore.com.hk` in `olCC` (moves from `To`/`BCC` if misplaced).
- **Form Lifecycle (`v0.0.8` invariant)**: In `CommandButton1_Click`, call `SaveAllStaffToHistory` **before** `AddAllEntriesToCurrentEmail` and execute `Unload Me` once at the end—calling form methods after `Unload Me` re-initializes blank controls.

## 4. Mandatory Coding Guardrails

1. **32/64-Bit APIs**: Use `Declare PtrSafe` and `LongPtr`/`LongLong`. Always wrap `SetWindowLongPtr` in `#If Win64 Then ... Alias "SetWindowLongPtrA" #Else ... Alias "SetWindowLongA" #End If` (`UserForm7.frm` & `client.bas`).
2. **Codepage Safety**: Never put raw non-ASCII/Chinese characters in `.frm`/`.bas`; use `ChrW(&H...)` and English comments only.
3. **Icons**: Keep in-memory 24×24 GDI DIB (`CreateDIBSection` + `OleCreatePictureIndirect`)—no external image files or Unicode emojis (Win7 compatibility).
4. **DOM Edits**: Always edit via `Word.Document` (`WordEditor`), never string-concatenating `MailItem.HTMLBody` for TIXI lines.
5. **Lock & Z-Order**: Always call `client.ReleaseGlobalLock` in `UserForm_QueryClose`. Parent modeless forms via `SetWindowLongPtr(..., GWLP_HWNDPARENT = -8, ...)`.
6. **Variable Scope**: `client.bas`, `CalPickerForm.frm`, `StaffHistoryDeleteForm.frm`, and `clsRdateCalBtn.cls` enforce `Option Explicit`; `'Option Explicit` is commented out in `UserForm7.frm`—explicitly `Dim` all new variables and avoid duplicate declarations.
