# Product Reference Workbench: vanilla JavaScript

No React, JSX, npm, or build tools. Extract this ZIP and open `index.html` in Edge or Chrome. Keep all JS and CSS files beside index.html. Internet access is needed for the SheetJS CDN used by the original application.

- `index.html`: HTML shell and ordered script imports
- `home.js`: Excel upload and saved workbook library
- `service-parts.js`: product-line/service parts summary
- `analysis-page.js`: style analysis shell and tabs
- `windchill.js`: Windchill parsing and matching
- `sap.js`: SAP parsing and matching
- `analysis-tables.js`: editable Results/Product Reference tables, source UI, copy functions, and events
- `core.js`: shared helpers, state, persistence and workbook processing
- `app-nav.js`: navigation and startup
- `style.css`: original styling

This is a source split of the original prodref.html, preserving its browser storage and workbook workflow. The four copy buttons are placed directly above the Windchill/SAP Where Used tables. The Analysis page still hosts the Windchill and SAP tabs because that is how the original navigation works; their parser functions live in separate JS files.
 
