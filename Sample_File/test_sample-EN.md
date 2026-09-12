# System Architecture & Modern Graphic Engine Upgrade

This document demonstrates the high-fidelity PDF and DOCX generation capabilities of the upgraded `md_Converter` suite.

---

## 1. Executive Summary & Pipeline Architecture
The system integrates a decoupled rendering architecture powered by headless Chromium (`msedge.exe` / `chrome.exe`) for publication-grade vector PDFs, alongside native Office Open XML compilation for editable Word (`.docx`) documents.

> [!NOTE]
> All typographic styles leverage modern web fonts (`Vazirmatn`, `Segoe UI`, `Consolas`) with full bidirectional text isolation.

> [!TIP]
> Use the default `--target=mobile` preset for optimal readability on mobile devices and 8–10 inch tablets without horizontal zooming.

> [!WARNING]
> If destination PDF files are locked by external viewer applications, ensure they are closed prior to batch conversion.

> [!CAUTION]
> Avoid modifying compiled assets directly; always maintain markdown source files as the single source of truth.

### Implementation Checklist
- [x] Executive header card with linear gradients and metadata tags
- [x] Responsive data tables with dark navy header styling
- [x] Bi-directional isolation for inline code and mixed Latin tokens
- [ ] Automated CI/CD document export pipeline

## 2. Project Roadmap & Milestone Tracker

| Phase | Milestone | Priority | Status | Owner |
| :---: | :--- | :---: | :---: | ---: |
| 01 | Headless Browser Rendering Engine | [Priority 1] | [Done] | Core Systems |
| 02 | Mobile & Tablet Viewport Presets | [High] | [Done] | UI/UX Team |
| 03 | Syntax Highlighting for Code Blocks | [Medium] | [NEW] | Tooling Team |
| 04 | Automated Table of Contents (TOC) | [Low] | [Recommended] | Architecture |

## 3. Pipeline Flowchart (Mermaid)

```mermaid
graph LR
    MD[Markdown Source .md] --> Engine{Engine Selection}
    Engine -- "--engine=graphic" --> Edge[Chromium Headless Renderer]
    Engine -- "--engine=word" --> COM[Microsoft Word COM]
    Edge --> PDF[Vector Publication PDF]
    COM --> DOCX[Office Word Document]
```

## 4. Reference Implementation
```python
def export_document(source_path: str, engine: str = "graphic", target: str = "mobile"):
    """Compiles Markdown into DOCX and vector PDF."""
    print(f"Exporting {source_path} using {engine} engine ({target} preset)")
    return True
```

This concludes the sample English document specification.
