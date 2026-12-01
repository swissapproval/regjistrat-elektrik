# Regjistri i instalimeve elektrike

Static Albanian form modeled on the electrical register layout. It captures the subject once, then supports multiple installation rows with fields corresponding to the register columns.

## Excel export

The page creates a browser-side `.xlsx` workbook with one `Elektriket` sheet and the same 12-column register structure shown in the HEC BOGOVA example. The workbook uses a matching title, merged headers, blue header cells, borders, wrapped text, and landscape printing. ExcelJS is loaded from a version-pinned CDN bundle.

Open `index.html` in a browser with an internet connection. Enter the subject, request reference if available, and one or more installation rows. The export button becomes available when the required fields are complete.
