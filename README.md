# SWPropEditor

A SolidWorks VBA macro for quick entry and editing of file properties (custom properties) of a part or assembly.

Макрос для SolidWorks (VBA) для зручного внесення та зміни File Properties деталі або збірки.

## Features

- Main window with the list of properties: **Property Name**, **Value / Text Expression**, **Evaluated Value** (read-only).
- **Apply to** selector: the general "Custom" tab or any configuration (configuration-specific properties).
- Values are written as text expressions (e.g. `$PRP:"SW-File Name"`, `"SW-Mass@@00@Part.SLDPRT"`).
- **Settings** button: add, delete, rename and reorder properties; choose the input type for each one:
  - *Text field* - free text / expression;
  - *Dropdown list* - editable list of items (the **...** button next to the list), free typing is still allowed.
- Default value per property with tokens `{FILE}`, `{CONFIG}`, `{DATE}`, `{USER}`.
- **Apply** (write without closing, refreshes Evaluated Value), **OK**, **Cancel**.
- Settings are stored in `%APPDATA%\SWPropEditor\settings.txt` (UTF-8, tab separated) and can be shared between users.

## Installation

1. In SolidWorks: *Tools -> Macro -> New...*, save e.g. `PropEditor.swp`.
2. In the VBA editor delete the default `Module1`.
3. *File -> Import File*: `src/modMain.bas` and `src/clsEditBtn.cls`.
4. Create three empty forms (*Insert -> UserForm*), set **(Name)** in Properties (F4) and paste the code (F7) from `src/forms/`:

   | Form name      | Code file                          |
   |----------------|------------------------------------|
   | `frmProps`     | `src/forms/frmProps.code.txt`      |
   | `frmSettings`  | `src/forms/frmSettings.code.txt`   |
   | `frmListEdit`  | `src/forms/frmListEdit.code.txt`   |

   All controls are created at run time, so the forms must stay empty.
5. Make sure *Tools -> References* contains SolidWorks type libraries (added automatically to new macros), then *Debug -> Compile*.
6. Run `modMain.main`.

## Notes

- Hand-written `.frm` files cannot be imported (they need a binary `.frx`), that is why form code is stored as plain text.
- Only properties listed in Settings are touched; other properties of the file are left as they are.
- UI is in English; source files are ASCII-only to avoid code page problems.
