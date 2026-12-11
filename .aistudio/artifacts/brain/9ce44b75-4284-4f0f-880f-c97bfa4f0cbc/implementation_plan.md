# Implementation Plan - Mazen Docs PRO Advanced Features

## Overview
This plan outlines the implementation of the requested features for **Mazen Docs PRO 2026**:
1. **Document Division & Section Breaks**: Add section break insertion in `WordRibbon` with independent page numbering reset per section.
2. **Cloud Storage Integration**: Connect Google Drive, Dropbox, and OneDrive with simulated cloud open/save modal and local sync.
3. **Template Library**: Comprehensive pre-built templates for Word (CVs, official letters, agendas) and Excel (expenses, project planning, content calendars).
4. **Real-Time Collaboration**: Multi-user presence simulation and live sync simulation with visual indicators.

---

## Proposed Changes

### 1. Section Breaks & Independent Page Numbering
- Update `WordRibbon` (`src/components/WordEditor/WordRibbon.tsx` / `Office2026InsertRibbon.tsx`) to add a "تقسيم المستند / فصول" (Section Break) button.
- Insert HTML page-break and section-break tags (`<div class="word-section-break" data-section-id="..." data-reset-page="true">`) into `contentHtml`.
- Enhance pagination footer to detect section boundaries and reset page numbering per section.

### 2. Cloud Storage Integration (Google Drive, Dropbox, OneDrive)
- Create `CloudStorageModal.tsx` for browsing, opening, and saving files to Google Drive, Dropbox, and OneDrive (using simulated cloud storage backed by `localStorage` or mock API folders).
- Add cloud export/import buttons to the TopHeader and File menu.

### 3. Template Library for Word & Excel
- Enhance `DocumentTemplateLibrary.tsx` and create `ExcelTemplateLibrary.tsx` with professional templates (CVs, official letters, agendas, expense tracking, project planning, content calendar).
- Provide quick one-click insertion into the active document or spreadsheet.

### 4. Real-Time Collaboration Simulation
- Add a collaboration toolbar and presence indicator badge ("متصلون الآن: 3 مستخدمين") in `TopHeader` and `StatusBar`.
- Simulate live multi-user editing cursors and simulated updates in `App.tsx`.

---

## Verification Plan
- Compile applet with `compile_applet`.
- Run `lint_applet` to check for TypeScript errors.
- Verify UI responsiveness and correct RTL layout.
