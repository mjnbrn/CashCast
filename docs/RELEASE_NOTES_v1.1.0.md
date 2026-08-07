# TheoryCashing v1.1.0

CashCast is now **TheoryCashing**.

This release updates the product identity, workbook branding, documentation, distribution filenames, and project links. The day-by-day cash-flow forecasting engine remains functionally unchanged.

## What changed

- Renamed the product from CashCast to TheoryCashing.
- Renamed the release workbook to `TheoryCashing.xlsm`.
- Reorganized the documentation into a concise repository README, a user guide, and a detailed technical guide.
- Renamed the downloadable manual to `TheoryCashing_User_Guide.pdf`.
- Centralized user-facing product branding in the exported VBA source.
- Updated generated forecast and setup-sheet branding.
- Updated screenshots and project links for the TheoryCashing identity.

## Compatibility

Compatibility-sensitive worksheet names, Excel table names, forecast structure, and public VBA entry points remain unchanged. Existing CashCast workbooks remain usable; users who want the TheoryCashing branding and updated documentation should download the new release workbook.

## Important security notice

TheoryCashing is a macro-enabled Excel workbook. Excel or Windows may block macros in files downloaded from the Internet. Only unblock and enable macros after confirming that you trust the file and its source. The exported VBA source is available in [`src/Module1.bas`](../src/Module1.bas) for inspection.

## Documentation

- [User Guide](USER_GUIDE.md)
- [Technical Guide](TECHNICAL_GUIDE.md)
- [VBA source](../src/Module1.bas)

## Historical note

The original CashCast v1.0.0 release remains part of the project's release history. TheoryCashing v1.1.0 continues that project under its new name.
