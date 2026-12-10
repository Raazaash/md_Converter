#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Markdown Editor for md_Converter
Powered by Edge WebView2 via pywebview.
Features English UI, full Persian / RTL auto-detection, swapped layout (Editor on Right in RTL),
Undo/Redo (Ctrl+Z, Ctrl+Y), Save (Ctrl+S), topmost on-top display, and maximized startup.
"""

import os
import sys
import json
import base64
import subprocess
import tempfile
import time
import io
import ctypes
from ctypes import wintypes
import re
import tkinter as tk
from tkinter import filedialog
from PIL import Image as PILImage

try:
    import webview
except ImportError:
    webview = None

EDITOR_HTML = r"""<!DOCTYPE html>
<html lang="en" dir="ltr">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Markdown Editor</title>
  <link rel="icon" type="image/x-icon" href="app_icon.ico">
  <!-- INITIAL_DATA_PLACEHOLDER -->
  <!-- KATEX_CSS_PLACEHOLDER -->
  <!-- KATEX_JS_PLACEHOLDER -->
  <script src="marked.min.js"></script>
  <script src="mermaid.min.js"></script>
  <style>
    :root {
      --bg-primary: #0f172a;
      --bg-secondary: #1e293b;
      --bg-surface: #334155;
      --bg-editor: #090d16;
      --bg-preview: #0d131f;
      --border-color: #334155;
      --border-focus: #3b82f6;
      --text-main: #f8fafc;
      --text-muted: #94a3b8;
      --accent-blue: #2563eb;
      --accent-hover: #1d4ed8;
      --accent-teal: #0d9488;
      --badge-green: #10b981;
      --badge-amber: #f59e0b;
      --badge-red: #ef4444;
      --font-ui: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, sans-serif;
      --font-persian: 'Vazirmatn', 'Sahel', 'Shabnam', 'Segoe UI', Tahoma, system-ui, sans-serif;
      --font-mono: 'Cascadia Code', 'Consolas', 'Courier New', monospace;
      --editor-font-size: 14.5px;
      --preview-font-size: 14px;
    }

    [data-theme="light"] {
      --bg-primary: #f8fafc;
      --bg-secondary: #ffffff;
      --bg-surface: #e2e8f0;
      --bg-editor: #ffffff;
      --bg-preview: #f8fafc;
      --border-color: #cbd5e1;
      --border-focus: #2563eb;
      --text-main: #0f172a;
      --text-muted: #64748b;
      --accent-blue: #2563eb;
      --accent-hover: #1d4ed8;
    }

    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
      user-select: none;
    }

    body {
      font-family: var(--font-ui);
      background: var(--bg-primary);
      color: var(--text-main);
      height: 100vh;
      display: flex;
      flex-direction: column;
      overflow: hidden;
    }

    /* Header Nav */
    header {
      background: var(--bg-secondary);
      border-bottom: 1px solid var(--border-color);
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 6px 14px;
      gap: 12px;
      flex-wrap: nowrap;
      z-index: 10;
    }

    .header-left, .header-right {
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .app-title {
      font-weight: 700;
      font-size: 13px;
      color: var(--text-main);
      display: flex;
      align-items: center;
      gap: 6px;
      letter-spacing: 0.3px;
    }
    /* Unified Dynamic Save Button */
    .btn-save {
      transition: all 0.2s ease;
      min-width: 84px;
      justify-content: center;
      user-select: none;
    }
    .btn-save.is-unsaved {
      background: #ea580c;
      border-color: #c2410c;
      color: #ffffff;
      font-weight: 600;
      box-shadow: none;
    }
    .btn-save.is-unsaved:hover {
      background: #c2410c;
      border-color: #9a3412;
    }
    .btn-save.is-saved {
      background: var(--bg-surface);
      border-color: var(--border-color);
      color: var(--text-muted);
      font-weight: 500;
      box-shadow: none;
    }
    .btn-save.is-saved:hover {
      border-color: var(--border-focus);
      color: var(--text-main);
    }
    .save-dot {
      color: #ffedd5;
      font-size: 10px;
      line-height: 1;
      display: inline-block;
      margin-inline-end: 4px;
    }
    .save-check {
      color: var(--badge-green);
      font-weight: 700;
      font-size: 11px;
      line-height: 1;
      display: inline-block;
      margin-inline-end: 4px;
    }
    .btn-save.just-saved {
      animation: saveGlow 1.2s ease-out;
    }
    @keyframes saveGlow {
      0% {
        border-color: var(--badge-green);
        box-shadow: 0 0 0 2px rgba(16, 185, 129, 0.45);
        color: var(--badge-green);
      }
      100% {
        border-color: var(--border-color);
        box-shadow: none;
        color: var(--text-muted);
      }
    }

    /* Header Search Box */
    .header-search {
      display: flex;
      flex-direction: column;
      justify-content: center;
      flex: 0 1 310px;
      min-width: 170px;
      position: relative;
      direction: ltr;
    }

    .search-box-wrapper {
      display: flex;
      align-items: center;
      width: 100%;
      height: 28px;
      box-sizing: border-box;
      background: var(--bg-surface);
      border: 1px solid var(--border-color);
      border-radius: 6px;
      padding: 0 6px;
      gap: 4px;
      transition: border-color 0.15s, box-shadow 0.15s;
    }

    .search-box-wrapper:focus-within {
      border-color: var(--border-focus);
      box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.25);
    }

    .search-icon {
      font-size: 11px;
      color: var(--text-muted);
      display: flex;
      align-items: center;
      user-select: none;
      opacity: 0.75;
      padding-left: 2px;
    }

    #editor-search-input {
      flex: 1;
      background: transparent;
      border: none;
      outline: none;
      color: var(--text-main);
      font-family: var(--font-ui);
      font-size: 12px;
      min-width: 50px;
      user-select: text;
    }

    #editor-search-input::placeholder {
      color: var(--text-muted);
      opacity: 0.7;
    }

    .search-count {
      font-size: 10.5px;
      color: var(--text-muted);
      white-space: nowrap;
      user-select: none;
      font-family: var(--font-mono);
      padding: 0 2px;
    }

    .search-count.no-matches {
      color: var(--badge-amber);
    }

    .search-nav-btn {
      background: transparent;
      border: none;
      color: var(--text-muted);
      cursor: pointer;
      font-size: 10px;
      padding: 2px 4px;
      border-radius: 3px;
      display: flex;
      align-items: center;
      justify-content: center;
      line-height: 1;
      transition: background 0.15s, color 0.15s;
    }

    .search-nav-btn:hover:not(:disabled) {
      background: var(--bg-secondary);
      color: var(--text-main);
    }

    .search-nav-btn:disabled {
      opacity: 0.3;
      cursor: default;
    }

    #btn-search-clear {
      font-size: 11px;
      display: none;
    }

    #btn-toggle-replace {
      font-size: 12px;
    }

    .replace-box-wrapper {
      display: flex;
      align-items: center;
      width: 100%;
      background: var(--bg-surface);
      border: 1px solid var(--border-color);
      border-radius: 6px;
      padding: 2px 6px;
      gap: 4px;
      margin-top: 3px;
      transition: border-color 0.15s, box-shadow 0.15s;
    }

    .replace-box-wrapper:focus-within {
      border-color: var(--border-focus);
      box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.25);
    }

    #editor-replace-input {
      flex: 1;
      background: transparent;
      border: none;
      outline: none;
      color: var(--text-main);
      font-family: var(--font-ui);
      font-size: 11.5px;
      min-width: 40px;
      user-select: text;
    }

    #editor-replace-input::placeholder {
      color: var(--text-muted);
      opacity: 0.7;
    }

    .replace-action-btn {
      background: var(--bg-secondary);
      border: 1px solid var(--border-color);
      color: var(--text-main);
      font-family: var(--font-ui);
      font-size: 10px;
      padding: 2px 6px;
      border-radius: 3px;
      cursor: pointer;
      white-space: nowrap;
      transition: background 0.15s, border-color 0.15s;
    }

    .replace-action-btn:hover {
      background: var(--accent-blue);
      border-color: var(--accent-blue);
      color: #ffffff;
    }

    .search-nav-btn.active {
      background: var(--accent-blue);
      color: #ffffff;
    }

    mark.search-highlight {
      background: rgba(234, 179, 8, 0.4);
      color: inherit;
      border-radius: 2px;
      padding: 0 1px;
    }

    mark.search-highlight.active-match {
      background: #f59e0b;
      color: #000000;
      font-weight: 600;
    }

    /* Buttons */
    .btn {
      font-family: var(--font-ui);
      font-size: 12px;
      height: 28px;
      box-sizing: border-box;
      padding: 0 10px;
      border-radius: 6px;
      border: 1px solid var(--border-color);
      background: var(--bg-secondary);
      color: var(--text-main);
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 5px;
      line-height: 1;
      transition: all 0.15s ease;
      font-weight: 500;
      white-space: nowrap;
    }
    #btn-theme-toggle,
    #btn-open-folder {
      min-width: 28px;
      padding: 0 6px;
    }
    .btn-rtl-toggle {
      transition: all 0.15s ease;
      user-select: none;
    }
    .btn-rtl-toggle.active {
      background: var(--accent-blue);
      border-color: var(--accent-blue);
      color: #ffffff;
      font-weight: 600;
      box-shadow: none;
    }
    .btn-rtl-toggle .rtl-icon {
      display: inline-block;
      vertical-align: middle;
      flex-shrink: 0;
    }
    .btn:hover {
      background: var(--bg-surface);
      border-color: var(--border-focus);
    }
    .btn-pulse {
      animation: pulseHighlight 1.2s ease-in-out infinite;
      border-color: var(--badge-amber) !important;
      color: var(--badge-amber) !important;
    }
    @keyframes pulseHighlight {
      0%, 100% { transform: scale(1); box-shadow: 0 0 0 0 rgba(245, 158, 11, 0.4); }
      50% { transform: scale(1.04); box-shadow: 0 0 0 4px rgba(245, 158, 11, 0); }
    }
    .btn-primary {
      background: var(--accent-blue);
      border-color: var(--accent-blue);
      color: #ffffff;
      font-weight: 600;
    }
    .btn-primary:hover {
      background: var(--accent-hover);
      border-color: var(--accent-hover);
    }
    .btn-teal {
      background: var(--accent-teal);
      border-color: var(--accent-teal);
      color: #ffffff;
      font-weight: 600;
    }
    .btn-teal:hover {
      filter: brightness(1.1);
    }
    /* Convert Button & Popover */
    .convert-widget {
      position: relative;
      display: inline-flex;
    }
    .convert-popover {
      position: absolute;
      top: calc(100% + 8px);
      right: 0;
      width: 290px;
      background: var(--bg-secondary);
      border: 1px solid var(--border-color);
      border-radius: 8px;
      box-shadow: 0 12px 30px rgba(0, 0, 0, 0.45);
      padding: 12px;
      z-index: 100;
      display: none;
      flex-direction: column;
      gap: 12px;
      text-align: left;
      direction: ltr;
    }
    .convert-popover.show {
      display: flex;
      animation: popoverFadeIn 0.15s ease-out;
    }
    @keyframes popoverFadeIn {
      from { opacity: 0; transform: translateY(-5px); }
      to { opacity: 1; transform: translateY(0); }
    }
    .popover-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      border-bottom: 1px solid var(--border-color);
      padding-bottom: 7px;
    }
    .popover-title {
      font-size: 12px;
      font-weight: 700;
      color: var(--text-main);
      display: flex;
      align-items: center;
      gap: 6px;
    }
    .popover-close {
      background: transparent;
      border: none;
      color: var(--text-muted);
      font-size: 13px;
      cursor: pointer;
      padding: 1px 5px;
      border-radius: 4px;
      line-height: 1;
    }
    .popover-close:hover {
      background: var(--bg-surface);
      color: var(--text-main);
    }
    .popover-section {
      display: flex;
      flex-direction: column;
      gap: 6px;
    }
    .section-label {
      font-size: 10.5px;
      font-weight: 700;
      color: var(--text-muted);
      text-transform: uppercase;
      letter-spacing: 0.5px;
    }
    .option-pill-group {
      display: flex;
      gap: 6px;
    }
    .option-pill {
      flex: 1;
      background: var(--bg-surface);
      border: 1px solid var(--border-color);
      border-radius: 6px;
      padding: 6px 8px;
      cursor: pointer;
      text-align: left;
      transition: all 0.15s ease;
      color: var(--text-main);
      display: flex;
      flex-direction: column;
      gap: 2px;
    }
    .option-pill:hover {
      border-color: var(--border-focus);
    }
    .option-pill.active {
      background: rgba(37, 99, 235, 0.18);
      border-color: var(--accent-blue);
    }
    .pill-title {
      font-size: 11.5px;
      font-weight: 600;
      color: var(--text-main);
    }
    .option-pill.active .pill-title {
      color: var(--accent-blue);
    }
    .pill-desc {
      font-size: 9.5px;
      color: var(--text-muted);
    }
    .checkbox-group {
      display: flex;
      gap: 14px;
    }
    .custom-checkbox {
      display: flex;
      align-items: center;
      gap: 6px;
      font-size: 12px;
      color: var(--text-main);
      cursor: pointer;
      user-select: none;
    }
    .custom-checkbox input[type="checkbox"] {
      accent-color: var(--accent-blue);
      cursor: pointer;
      width: 14px;
      height: 14px;
    }
    .popover-footer {
      border-top: 1px solid var(--border-color);
      padding-top: 10px;
    }
    .btn-popover-convert {
      width: 100%;
      height: 32px;
      justify-content: center;
      padding: 0 12px;
    }
    .btn-group {
      display: inline-flex;
      align-items: center;
      background: var(--bg-surface);
      border: 1px solid var(--border-color);
      border-radius: 6px;
      height: 28px;
      box-sizing: border-box;
      padding: 0;
      gap: 0;
      overflow: hidden;
    }
    .btn-group .btn-icon {
      background: transparent;
      border: none;
      color: var(--text-muted);
      height: 100%;
      box-sizing: border-box;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      padding: 0 10px;
      border-radius: 0;
      font-size: 12px;
      line-height: 1;
      cursor: pointer;
      font-weight: 500;
      transition: all 0.15s ease;
      white-space: nowrap;
    }
    .btn-group .btn-icon:not(:last-child) {
      border-right: 1px solid var(--border-color);
    }
    .btn-group .btn-icon.active {
      background: var(--accent-blue);
      color: #ffffff;
      font-weight: 600;
    }

    /* Toolbar */
    .toolbar {
      background: var(--bg-secondary);
      border-bottom: 1px solid var(--border-color);
      display: flex;
      align-items: center;
      gap: 4px;
      padding: 4px 14px;
      overflow-x: hidden;
      flex-shrink: 0;
      white-space: nowrap;
      scrollbar-width: none;
      -ms-overflow-style: none;
    }
    .toolbar::-webkit-scrollbar {
      display: none;
    }
    .tool-btn {
      background: transparent;
      border: 1px solid transparent;
      color: var(--text-main);
      padding: 3px 8px;
      border-radius: 5px;
      font-size: 12px;
      cursor: pointer;
      font-family: var(--font-ui);
      font-weight: 500;
      transition: background 0.15s, border-color 0.15s;
      white-space: nowrap;
      display: inline-flex;
      align-items: center;
      gap: 4px;
    }
    .tool-btn:hover {
      background: var(--bg-surface);
      border-color: var(--border-color);
    }
    .tool-sep {
      width: 1px;
      height: 18px;
      background: var(--border-color);
      margin: 0 4px;
      flex-shrink: 0;
    }
    @media (max-width: 1180px) {
      .toolbar .tool-btn {
        padding: 3px 6px;
      }
    }

    /* Workspace */
    .workspace {
      flex: 1;
      display: flex;
      flex-direction: row;
      overflow: hidden;
      position: relative;
    }

    /* In RTL mode, swap panes: Editor on the RIGHT, Preview on the LEFT */
    .workspace.rtl-layout {
      flex-direction: row-reverse;
    }

    .editor-pane {
      flex: 1;
      display: flex;
      flex-direction: column;
      border: none;
      background: var(--bg-editor);
      min-width: 180px;
      overflow: hidden;
      position: relative;
    }

    .workspace.rtl-layout .editor-pane {
      border: none;
    }

    .workspace-splitter {
      width: 5px;
      background: var(--border-color);
      cursor: col-resize;
      flex-shrink: 0;
      position: relative;
      transition: background 0.15s ease;
      user-select: none;
      z-index: 10;
    }

    .workspace-splitter:hover,
    .workspace-splitter.dragging {
      background: var(--accent-blue);
    }

    .workspace-splitter::after {
      content: '';
      position: absolute;
      top: 0;
      bottom: 0;
      left: -4px;
      right: -4px;
      cursor: col-resize;
    }

    #editor-textarea {
      flex: 1;
      background: var(--bg-editor);
      color: var(--text-main);
      border: none;
      outline: none;
      resize: none;
      padding: 16px 20px;
      font-family: var(--font-persian);
      font-size: var(--editor-font-size, 14.5px);
      line-height: calc(var(--editor-font-size, 14.5px) * 1.72);
      direction: rtl;
      unicode-bidi: plaintext;
      text-align: start;
      user-select: text;
      white-space: pre-wrap;
      word-break: break-word;
      overflow-wrap: break-word;
      overflow-y: auto;
      overflow-x: hidden;
      tab-size: 2;
    }

    .preview-pane {
      flex: 1;
      background: var(--bg-preview);
      padding: 24px 32px;
      overflow-y: auto;
      overflow-x: hidden;
      min-width: 180px;
      direction: rtl;
      line-height: 1.85;
      font-family: var(--font-persian);
      font-size: var(--preview-font-size, 14px);
      word-break: break-word;
      overflow-wrap: break-word;
      position: relative;
      cursor: text;
      outline: none;
    }

    .preview-pane,
    .preview-pane * {
      user-select: text !important;
      -webkit-user-select: text !important;
    }

    .preview-pane ::selection {
      background: rgba(37, 99, 235, 0.35);
      color: inherit;
    }

    [data-theme="light"] .preview-pane ::selection {
      background: rgba(37, 99, 235, 0.25);
      color: inherit;
    }

    .preview-pane a {
      color: var(--accent-blue);
      text-decoration: underline;
      cursor: pointer;
    }

    /* Preview Markdown Styling */
    .preview-pane h1, .preview-pane h2, .preview-pane h3, .preview-pane h4 {
      color: var(--text-main);
      margin-top: 24px;
      margin-bottom: 12px;
      line-height: 1.4;
    }
    .preview-pane h1 {
      font-size: calc(var(--preview-font-size, 14px) * 1.71);
      border-bottom: 2px solid var(--accent-blue);
      padding-bottom: 8px;
    }
    .preview-pane h2 {
      font-size: calc(var(--preview-font-size, 14px) * 1.43);
      border-bottom: 1px solid var(--border-color);
      padding-bottom: 6px;
    }
    .preview-pane h3 { font-size: calc(var(--preview-font-size, 14px) * 1.21); }
    .preview-pane p {
      margin-bottom: 14px;
      font-size: var(--preview-font-size, 14px);
      text-align: start;
      unicode-bidi: plaintext;
    }
    .preview-pane hr {
      border: none;
      height: 1px;
      background: var(--border-color);
      margin: 24px 0;
    }
    .preview-pane ul, .preview-pane ol {
      margin: 12px 24px 16px 24px;
      font-size: var(--preview-font-size, 14px);
    }
    .preview-pane li {
      margin-bottom: 6px;
      text-align: start;
      unicode-bidi: plaintext;
    }

    /* Directional Alignment Rules */
    .preview-pane p[dir="ltr"],
    .preview-pane li[dir="ltr"],
    .preview-pane h1[dir="ltr"],
    .preview-pane h2[dir="ltr"],
    .preview-pane h3[dir="ltr"],
    .preview-pane h4[dir="ltr"],
    .preview-pane blockquote[dir="ltr"],
    .preview-pane ul[dir="ltr"],
    .preview-pane ol[dir="ltr"],
    .preview-pane table[dir="ltr"],
    .preview-pane th[dir="ltr"],
    .preview-pane td[dir="ltr"],
    .preview-pane[dir="ltr"] p:not([dir="rtl"]),
    .preview-pane[dir="ltr"] li:not([dir="rtl"]),
    .preview-pane[dir="ltr"] h1:not([dir="rtl"]),
    .preview-pane[dir="ltr"] h2:not([dir="rtl"]),
    .preview-pane[dir="ltr"] h3:not([dir="rtl"]),
    .preview-pane[dir="ltr"] h4:not([dir="rtl"]) {
      direction: ltr;
      text-align: left;
    }

    .preview-pane p[dir="rtl"],
    .preview-pane li[dir="rtl"],
    .preview-pane h1[dir="rtl"],
    .preview-pane h2[dir="rtl"],
    .preview-pane h3[dir="rtl"],
    .preview-pane h4[dir="rtl"],
    .preview-pane blockquote[dir="rtl"],
    .preview-pane ul[dir="rtl"],
    .preview-pane ol[dir="rtl"],
    .preview-pane table[dir="rtl"],
    .preview-pane th[dir="rtl"],
    .preview-pane td[dir="rtl"],
    .preview-pane[dir="rtl"] p:not([dir="ltr"]),
    .preview-pane[dir="rtl"] li:not([dir="ltr"]),
    .preview-pane[dir="rtl"] h1:not([dir="ltr"]),
    .preview-pane[dir="rtl"] h2:not([dir="ltr"]),
    .preview-pane[dir="rtl"] h3:not([dir="ltr"]),
    .preview-pane[dir="rtl"] h4:not([dir="ltr"]) {
      direction: rtl;
      text-align: right;
    }

    /* Code styling */
    .preview-pane code {
      font-family: var(--font-mono);
      font-size: 12.5px;
      background: var(--bg-surface);
      padding: 2px 6px;
      border-radius: 4px;
      direction: ltr;
      display: inline-block;
      max-width: 100%;
      white-space: pre-wrap;
      word-break: break-word;
      overflow-wrap: break-word;
    }
    .preview-pane pre {
      background: #020617;
      border: 1px solid var(--border-color);
      border-radius: 8px;
      padding: 14px;
      margin: 14px 0;
      white-space: pre-wrap;
      word-break: break-word;
      word-wrap: break-word;
      overflow-wrap: break-word;
      overflow-x: hidden;
      direction: ltr;
      text-align: left;
    }
    .preview-pane pre code {
      background: transparent;
      padding: 0;
      color: #e2e8f0;
      display: block;
      white-space: pre-wrap;
      word-break: break-word;
      word-wrap: break-word;
      overflow-wrap: break-word;
    }

    /* KaTeX Math Styling */
    .preview-pane .katex,
    .preview-pane .katex-display,
    .preview-pane .katex-inline {
      direction: ltr !important;
      unicode-bidi: isolate !important;
    }
    .preview-pane .katex-display {
      margin: 16px 0;
      padding: 10px 14px;
      overflow-x: auto;
      overflow-y: hidden;
      text-align: center;
    }
    .preview-pane .katex-inline {
      display: inline-block;
      vertical-align: middle;
      padding: 0 2px;
    }
    .preview-pane .katex {
      color: var(--text-main);
    }

    /* In-Place Preview Block Editor */
    .preview-pane [data-block] {
      border-radius: 6px;
      transition: box-shadow 0.14s ease, background-color 0.14s ease;
    }
    .preview-pane [data-block]:hover {
      box-shadow: 0 0 0 1px rgba(59, 130, 246, 0.25);
    }
    .inline-block-editor-wrap {
      width: 100%;
      margin: 10px 0;
      border: 1.5px solid var(--border-focus);
      border-radius: 8px;
      background: var(--bg-editor);
      box-shadow: 0 4px 16px rgba(0, 0, 0, 0.22), 0 0 0 3px rgba(59, 130, 246, 0.15);
      overflow: hidden;
    }
    .inline-block-editor-bar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 4px 10px;
      background: var(--bg-secondary);
      border-bottom: 1px solid var(--border-color);
      font-family: var(--font-ui);
      font-size: 11px;
      color: var(--text-muted);
      direction: ltr !important;
      user-select: none !important;
      -webkit-user-select: none !important;
    }
    .inline-block-editor-badge {
      font-weight: 600;
      color: #60a5fa;
      text-transform: uppercase;
      letter-spacing: 0.4px;
    }
    [data-theme="light"] .inline-block-editor-badge {
      color: var(--accent-blue);
    }
    .inline-block-editor-hint {
      font-size: 10.5px;
      opacity: 0.85;
    }
    .inline-block-editor {
      display: block;
      width: 100%;
      border: none;
      outline: none;
      background: var(--bg-editor);
      color: var(--text-main);
      font-family: var(--font-persian);
      font-size: var(--preview-font-size, 14px);
      line-height: 1.75;
      padding: 10px 14px;
      resize: vertical;
      min-height: 44px;
      overflow-y: hidden;
      tab-size: 2;
    }
    .inline-block-editor.is-mono {
      font-family: var(--font-mono);
      font-size: calc(var(--preview-font-size, 14px) * 0.92);
      line-height: 1.6;
    }

    /* Mermaid Diagrams */
    .mermaid-wrap {
      position: relative;
      display: flex;
      justify-content: center;
      align-items: center;
      background: var(--bg-surface);
      border: 1px solid var(--border-color);
      border-radius: 8px;
      padding: 24px 14px 16px 14px;
      margin: 16px 0;
      overflow-x: auto;
      direction: ltr !important;
    }
    .mermaid-actions {
      position: absolute;
      top: 8px;
      right: 8px;
      display: flex;
      gap: 6px;
      opacity: 0.7;
      transition: opacity 0.2s ease, transform 0.2s ease;
      z-index: 10;
    }
    .mermaid-wrap:hover .mermaid-actions {
      opacity: 1;
    }
    .mermaid-action-btn {
      background: var(--bg-secondary);
      border: 1px solid var(--border-color);
      color: var(--text-muted);
      border-radius: 5px;
      padding: 3px 8px;
      font-size: 11px;
      font-family: var(--font-ui);
      display: inline-flex;
      align-items: center;
      gap: 4px;
      cursor: pointer;
      box-shadow: 0 1px 4px rgba(0, 0, 0, 0.18);
      transition: all 0.15s ease;
      user-select: none;
      white-space: nowrap;
    }
    .mermaid-action-btn:hover {
      background: var(--bg-surface);
      color: var(--text-main);
      border-color: var(--accent-blue);
      transform: translateY(-1px);
    }
    .mermaid-action-btn:active {
      transform: translateY(0);
    }
    .mermaid-action-btn:disabled {
      opacity: 0.6;
      cursor: wait;
    }
    .mermaid {
      text-align: center;
      direction: ltr !important;
      unicode-bidi: isolate !important;
      margin: 0;
      padding: 0;
      background: transparent !important;
      border: none !important;
      font-family: inherit;
      width: 100%;
      white-space: pre-wrap;
      word-break: break-word;
    }
    .mermaid svg {
      max-width: 100% !important;
      height: auto !important;
      font-family: var(--font-persian), 'Segoe UI', Tahoma, sans-serif !important;
    }
    .mermaid .node text,
    .mermaid .node foreignObject div,
    .mermaid .label text,
    .mermaid .label foreignObject div {
      font-family: var(--font-persian), 'Segoe UI', Tahoma, sans-serif !important;
      font-size: var(--mermaid-font-size, 18px) !important;
      text-align: center;
      line-height: 1.5;
    }
    .mermaid .edgeLabel text,
    .mermaid .edgeLabel foreignObject div {
      font-family: var(--font-persian), 'Segoe UI', Tahoma, sans-serif !important;
      font-size: calc(var(--mermaid-font-size, 18px) * 0.85) !important;
      text-align: center;
    }

    /* Tables */
    .preview-pane table {
      width: 100%;
      border-collapse: collapse;
      margin: 18px 0;
      font-size: 13px;
    }
    .preview-pane th, .preview-pane td {
      border: 1px solid var(--border-color);
      padding: 8px 12px;
      text-align: inherit;
      word-break: break-word;
    }
    .preview-pane th {
      background: var(--bg-surface);
      font-weight: 700;
      position: relative;
    }
    .preview-pane tr:nth-child(even) {
      background: rgba(255, 255, 255, 0.02);
    }
    .table-col-resizer {
      position: absolute;
      top: 0;
      bottom: 0;
      inset-inline-end: 0;
      width: 8px;
      cursor: col-resize !important;
      user-select: none !important;
      -webkit-user-select: none !important;
      z-index: 5;
    }
    .table-col-resizer::after {
      content: '';
      position: absolute;
      top: 3px;
      bottom: 3px;
      inset-inline-end: 1px;
      width: 2px;
      background: transparent;
      border-radius: 1px;
      transition: background 0.15s ease;
    }
    .table-col-resizer:hover::after,
    .table-col-resizer.is-resizing::after {
      background: var(--border-focus);
    }

    /* Blockquote */
    .preview-pane blockquote {
      border-inline-start: 4px solid var(--accent-blue);
      background: rgba(255, 255, 255, 0.03);
      padding: 10px 16px;
      margin: 16px 0;
      color: var(--text-muted);
      border-radius: 4px;
      font-style: italic;
      min-height: 22px;
    }
    [data-theme="light"] .preview-pane blockquote {
      background: rgba(0, 0, 0, 0.03);
      border-inline-start-color: var(--accent-blue);
      color: #475569;
    }
    .preview-pane blockquote p {
      margin-bottom: 0;
      font-size: var(--preview-font-size, 14px);
    }

    /* GitHub Callouts */
    .callout {
      border-inline-start: 4px solid #3b82f6;
      background: rgba(59, 130, 246, 0.08);
      border-radius: 6px;
      padding: 12px 16px;
      margin: 16px 0;
    }
    .callout-title {
      font-weight: 700;
      font-size: 13px;
      margin-bottom: 6px;
      display: flex;
      align-items: center;
      gap: 6px;
    }
    .callout-note { border-inline-start-color: #3b82f6; background: rgba(59, 130, 246, 0.08); }
    .callout-note .callout-title { color: #60a5fa; }
    .callout-tip { border-inline-start-color: #10b981; background: rgba(16, 185, 129, 0.08); }
    .callout-tip .callout-title { color: #34d399; }
    .callout-warning { border-inline-start-color: #f59e0b; background: rgba(245, 158, 11, 0.08); }
    .callout-warning .callout-title { color: #fbbf24; }
    .callout-caution, .callout-danger { border-inline-start-color: #ef4444; background: rgba(239, 68, 68, 0.08); }
    .callout-caution .callout-title, .callout-danger .callout-title { color: #f87171; }
    .callout-important { border-inline-start-color: #8b5cf6; background: rgba(139, 92, 246, 0.08); }
    .callout-important .callout-title { color: #a78bfa; }
    .callout > *:last-child { margin-bottom: 0; }

    /* Task lists */
    .preview-pane input[type="checkbox"] {
      margin-inline-end: 8px;
      vertical-align: middle;
      accent-color: var(--accent-blue);
    }

    /* Badges */
    .badge-pill {
      display: inline-block;
      padding: 1px 7px;
      border-radius: 9999px;
      font-size: 11px;
      font-weight: 600;
      margin: 0 3px;
      background: var(--bg-surface);
      color: var(--text-main);
      border: 1px solid var(--border-color);
    }

    /* Images in Preview */
    .preview-pane img {
      max-width: 100%;
      height: auto;
      display: block;
      margin: 16px auto;
      border-radius: 8px;
      box-shadow: 0 4px 14px rgba(0, 0, 0, 0.35);
      border: 1px solid var(--border-color);
    }

    /* Status Bar */
    footer {
      background: var(--bg-secondary);
      border-top: 1px solid var(--border-color);
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 4px 14px;
      font-size: 11px;
      color: var(--text-muted);
      flex-shrink: 0;
      direction: ltr;
    }
    .footer-stats {
      display: flex;
      gap: 16px;
    }
    .footer-help {
      display: flex;
      gap: 14px;
    }
    .kbd {
      background: var(--bg-surface);
      color: var(--text-main);
      padding: 1px 5px;
      border-radius: 4px;
      border: 1px solid var(--border-color);
      font-family: var(--font-mono);
      font-size: 10px;
    }

    /* Toast Notification */
    #toast {
      position: fixed;
      bottom: 40px;
      left: 50%;
      transform: translateX(-50%) translateY(20px);
      background: #10b981;
      color: #ffffff;
      padding: 8px 18px;
      border-radius: 8px;
      font-size: 12px;
      font-weight: 600;
      opacity: 0;
      pointer-events: none;
      transition: all 0.25s ease;
      z-index: 1000;
      box-shadow: 0 4px 12px rgba(0,0,0,0.3);
    }
    #toast.show {
      opacity: 1;
      transform: translateX(-50%) translateY(0);
    }

    /* View modes */
    .mode-editor-only .preview-pane { display: none !important; }
    .mode-editor-only .workspace-splitter,
    .mode-preview-only .workspace-splitter { display: none !important; }
    .mode-editor-only .editor-pane {
      border: none !important;
      width: 100% !important;
      flex: 1 1 auto !important;
    }
    .mode-preview-only .editor-pane { display: none !important; }
    .mode-preview-only .preview-pane {
      width: 100% !important;
      flex: 1 1 auto !important;
    }
  </style>
</head>
<body data-theme="dark">

  <!-- Header Bar -->
  <header>
    <div class="header-search">
      <div class="search-box-wrapper">
        <span class="search-icon" title="Find in document (Ctrl+F)">🔍</span>
        <input type="text" id="editor-search-input" placeholder="Find (Ctrl+F)" dir="auto" spellcheck="false" autocomplete="off" />
        <span id="search-count" class="search-count"></span>
        <button type="button" id="btn-search-prev" class="search-nav-btn" title="Previous match (Shift+Enter / Shift+F3)" disabled>▲</button>
        <button type="button" id="btn-search-next" class="search-nav-btn" title="Next match (Enter / F3)" disabled>▼</button>
        <button type="button" id="btn-toggle-replace" class="search-nav-btn" title="Toggle Replace (Ctrl+H)">⇄</button>
        <button type="button" id="btn-search-clear" class="search-nav-btn" title="Clear search (Esc)">✕</button>
      </div>
      <div class="replace-box-wrapper" id="replace-box-wrapper" style="display: none;">
        <span class="search-icon" title="Replace in document (Ctrl+H)">🔄</span>
        <input type="text" id="editor-replace-input" placeholder="Replace (Ctrl+H)" dir="auto" spellcheck="false" autocomplete="off" />
        <button type="button" id="btn-replace-one" class="replace-action-btn" title="Replace current match">Replace</button>
        <button type="button" id="btn-replace-all" class="replace-action-btn" title="Replace all occurrences">All</button>
      </div>
    </div>

    <div class="header-right">
      <div class="btn-group">
        <button class="btn-icon" id="btn-mode-editor" title="Toggle Editor pane">Editor</button>
        <button class="btn-icon active" id="btn-mode-preview" title="Toggle Preview pane">Preview</button>
      </div>

      <button class="btn btn-rtl-toggle" id="btn-dir-toggle" title="RTL Layout & Direction (Alt+D)" aria-pressed="true">
        <svg class="rtl-icon" viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <line x1="21" y1="6" x2="3" y2="6"></line>
          <line x1="21" y1="12" x2="9" y2="12"></line>
          <line x1="21" y1="18" x2="3" y2="18"></line>
          <polyline points="7 9 4 12 7 15"></polyline>
        </svg>
        <span>RTL</span>
      </button>
      <button class="btn" id="btn-theme-toggle" title="Toggle Theme">🌓</button>
      <button class="btn" id="btn-reload" title="Reload from disk (Ctrl+R / F5)">🔄 Reload</button>
      <button class="btn" id="btn-open-folder" title="Reveal in File Explorer">📂</button>
      <div class="convert-widget" id="convert-widget">
        <button class="btn btn-teal" id="btn-convert" title="Convert document">🚀 Convert</button>

        <div class="convert-popover" id="convert-popover">
          <div class="popover-header">
            <span class="popover-title">⚙️ Conversion Settings</span>
            <button class="popover-close" id="btn-close-popover" title="Close">✕</button>
          </div>

          <div class="popover-section">
            <span class="section-label">Style / Template</span>
            <div class="option-pill-group" id="group-engine">
              <button type="button" class="option-pill" data-engine="graphic">
                <span class="pill-title">Modern Graphic</span>
                <span class="pill-desc">Vazirmatn / Clean Tech</span>
              </button>
              <button type="button" class="option-pill" data-engine="classic">
                <span class="pill-title">Formal Classic</span>
                <span class="pill-desc">Times / Nazanin Official</span>
              </button>
            </div>
          </div>

          <div class="popover-section">
            <span class="section-label">Page Format</span>
            <div class="option-pill-group" id="group-target">
              <button type="button" class="option-pill" data-target="mobile">
                <span class="pill-title">Mobile & Tablet</span>
                <span class="pill-desc">155×235 mm</span>
              </button>
              <button type="button" class="option-pill" data-target="a4">
                <span class="pill-title">A4 Standard</span>
                <span class="pill-desc">210×297 mm</span>
              </button>
            </div>
          </div>

          <div class="popover-section">
            <span class="section-label">Output Formats</span>
            <div class="checkbox-group">
              <label class="custom-checkbox">
                <input type="checkbox" id="chk-export-pdf" checked>
                <span>PDF (.pdf)</span>
              </label>
              <label class="custom-checkbox">
                <input type="checkbox" id="chk-export-docx" checked>
                <span>Word (.docx)</span>
              </label>
            </div>
          </div>

          <div class="popover-section">
            <span class="section-label">Mermaid Flowcharts</span>
            <div class="checkbox-group">
              <label class="custom-checkbox">
                <input type="checkbox" id="chk-mermaid-bt">
                <span>Invert Direction: Bottom-to-Top (BT)</span>
              </label>
            </div>
            <div class="popover-field-row" style="margin-top: 8px; display: flex; align-items: center; justify-content: space-between; gap: 8px;">
              <label for="num-mermaid-font-size" style="font-size: 11.5px; color: var(--text-muted);">Font Size (px):</label>
              <input type="number" id="num-mermaid-font-size" min="9" max="36" step="1" value="18" style="width: 60px; padding: 3px 6px; border: 1px solid var(--border-color); border-radius: 4px; background: var(--bg-surface); color: var(--text-main); font-size: 12px; text-align: center;">
            </div>
          </div>

          <div class="popover-footer">
            <button class="btn btn-teal btn-popover-convert" id="btn-popover-convert">🚀 Convert Now</button>
          </div>
        </div>
      </div>
      <button class="btn btn-save is-saved" id="btn-save" title="All changes saved (Ctrl+S)"><span class="save-check">✓</span> <span>Saved</span></button>
    </div>
  </header>

  <!-- Formatting Toolbar -->
  <div class="toolbar">
    <button class="tool-btn" data-action="undo" title="Undo (Ctrl+Z)">↶</button>
    <button class="tool-btn" data-action="redo" title="Redo (Ctrl+Y)">↷</button>
    <div class="tool-sep"></div>
    <button class="tool-btn" data-action="h1" title="Heading 1 (#)">#</button>
    <button class="tool-btn" data-action="h2" title="Heading 2 (##)">##</button>
    <button class="tool-btn" data-action="h3" title="Heading 3 (###)">###</button>
    <div class="tool-sep"></div>
    <button class="tool-btn" data-action="bold" title="Bold (Ctrl+B)"><b>B</b></button>
    <button class="tool-btn" data-action="italic" title="Italic (Ctrl+I)"><i>I</i></button>
    <button class="tool-btn" data-action="strike" title="Strikethrough (~~)"><s>S</s></button>
    <div class="tool-sep"></div>
    <button class="tool-btn" data-action="link" title="Insert Link (Ctrl+K)">🔗</button>
    <button class="tool-btn" data-action="image" title="Insert Image">🖼️</button>
    <button class="tool-btn" data-action="code-inline" title="Inline Code (`code`)">&lt;/&gt;</button>
    <button class="tool-btn" data-action="code-block" title="Code Block (```{ }```)"><code>{ }</code></button>
    <button class="tool-btn" data-action="quote" title="Blockquote (> )">❝</button>
    <div class="tool-sep"></div>
    <button class="tool-btn" data-action="callout-note" title="Note Callout ([!NOTE])">ℹ️</button>
    <button class="tool-btn" data-action="callout-tip" title="Tip Callout ([!TIP])">💡</button>
    <button class="tool-btn" data-action="callout-important" title="Important Callout ([!IMPORTANT])">🟣</button>
    <button class="tool-btn" data-action="callout-warning" title="Warning Callout ([!WARNING])">⚠️</button>
    <button class="tool-btn" data-action="callout-caution" title="Caution Callout ([!CAUTION])">🛑</button>
    <div class="tool-sep"></div>
    <button class="tool-btn" data-action="bullet" title="Bullet List (- )">•</button>
    <button class="tool-btn" data-action="number" title="Numbered List (1. )">1.</button>
    <button class="tool-btn" data-action="task" title="Task Item (- [ ] )">☑</button>
    <button class="tool-btn" data-action="table" title="Table">⊞</button>
    <button class="tool-btn" data-action="hr" title="Horizontal Line (---)">―</button>
    <div class="tool-spacer" style="flex: 1;"></div>
    <div class="tool-sep"></div>
    <button class="tool-btn" id="btn-font-dec" title="Zoom Out (Ctrl+Minus)">A−</button>
    <button class="tool-btn" id="btn-font-reset" title="Reset Zoom (Ctrl+0)" style="font-size: 11px; min-width: 44px; justify-content: center;"><span id="lbl-font-zoom">100%</span></button>
    <button class="tool-btn" id="btn-font-inc" title="Zoom In (Ctrl+Plus)">A+</button>
  </div>

  <!-- Main Workspace -->
  <div class="workspace mode-preview-only" id="workspace">
    <div class="editor-pane" id="editor-pane">
      <textarea id="editor-textarea" spellcheck="false" placeholder="Type or paste Markdown content here..."></textarea>
    </div>
    <div class="workspace-splitter" id="workspace-splitter" title="تغییر عرض پنل‌ها"></div>
    <div class="preview-pane" id="preview-pane" tabindex="0"></div>
  </div>

  <!-- Footer Status Bar -->
  <footer>
    <div class="footer-stats">
      <span id="stat-words">Words: 0</span>
      <span id="stat-chars">Characters: 0</span>
      <span id="stat-lines">Lines: 1</span>
      <span id="stat-dir">Direction: RTL</span>
    </div>
    <div class="footer-help">
      <span><span class="kbd">Ctrl+S</span> Save</span>
      <span><span class="kbd">Ctrl+R</span> Reload</span>
      <span><span class="kbd">Ctrl+F</span> Find</span>
      <span><span class="kbd">Ctrl+H</span> Replace</span>
      <span><span class="kbd">Ctrl+K</span> Link</span>
      <span><span class="kbd">Ctrl+Z</span> Undo</span>
      <span><span class="kbd">Ctrl+Y</span> Redo</span>
      <span><span class="kbd">Ctrl+B</span> Bold</span>
      <span><span class="kbd">Alt+D</span> RTL/LTR</span>
    </div>
  </footer>

  <div id="toast">Saved</div>

  <script>
    const textarea = document.getElementById('editor-textarea');
    const preview = document.getElementById('preview-pane');
    const btnSave = document.getElementById('btn-save');
    const btnDirToggle = document.getElementById('btn-dir-toggle');
    const statWords = document.getElementById('stat-words');
    const statChars = document.getElementById('stat-chars');
    const statLines = document.getElementById('stat-lines');
    const statDir = document.getElementById('stat-dir');
    const toast = document.getElementById('toast');
    const workspace = document.getElementById('workspace');
    const searchInput = document.getElementById('editor-search-input');
    const searchCount = document.getElementById('search-count');
    const btnSearchPrev = document.getElementById('btn-search-prev');
    const btnSearchNext = document.getElementById('btn-search-next');
    const btnSearchClear = document.getElementById('btn-search-clear');
    const replaceBoxWrapper = document.getElementById('replace-box-wrapper');
    const editorReplaceInput = document.getElementById('editor-replace-input');
    const btnToggleReplace = document.getElementById('btn-toggle-replace');
    const btnReplaceOne = document.getElementById('btn-replace-one');
    const btnReplaceAll = document.getElementById('btn-replace-all');
    const btnReload = document.getElementById('btn-reload');

    let searchMatches = [];
    let currentMatchIndex = -1;
    let searchDebounceTimer = null;

    let isDirty = false;
    let currentFilePath = "";
    let isRTL = true;
    let debounceTimer = null;
    const tableWidths = {};
    const PERSIAN_CHAR_REGEX = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;

    // Setup marked custom renderer for block-aware data-block and data-line tracking
    if (window.marked && typeof window.marked.use === 'function') {
      window.marked.use({
        breaks: true,
        gfm: true,
        extensions: [
          {
            name: 'blockMath',
            level: 'block',
            start(src) {
              const m = src.match(/(?:^|\n) {0,3}\$\$/);
              return m ? m.index + (m[0].startsWith('\n') ? 1 : 0) : -1;
            },
            tokenizer(src, tokens) {
              const match = src.match(/^ {0,3}\$\$([\s\S]+?)\$\$ *(?:\n+|$)/);
              if (match) {
                return {
                  type: 'blockMath',
                  raw: match[0],
                  text: match[1].trim()
                };
              }
            },
            renderer(token) {
              let attrs = '';
              if (token.blockId !== undefined) attrs += ` data-block="${token.blockId}"`;
              if (token.line !== undefined) attrs += ` data-line="${token.line}"`;
              if (typeof window.katex !== 'undefined') {
                try {
                  return `<div class="katex-display ltr-isolate" dir="ltr"${attrs}>` +
                         window.katex.renderToString(token.text, { displayMode: true, throwOnError: false }) +
                         `</div>\n`;
                } catch (e) {}
              }
              return `<div class="katex-display ltr-isolate" dir="ltr"${attrs}>` + escapeHtml(token.text) + `</div>\n`;
            }
          },
          {
            name: 'inlineMath',
            level: 'inline',
            start(src) { return src.indexOf('$'); },
            tokenizer(src, tokens) {
              if (src.startsWith('$$')) {
                const m2 = src.match(/^\$\$((?:\\\$|[^\$])+?)\$\$/);
                if (m2) {
                  return {
                    type: 'inlineMath',
                    raw: m2[0],
                    text: m2[1].trim(),
                    displayMode: true
                  };
                }
                return;
              }
              const match = src.match(/^\$((?:\\\$|[^\$\n])+?)\$/);
              if (match) {
                const content = match[1];
                if (/^\d+(\.\d+)?\s+and\s+/.test(content)) return;
                if (/^\s/.test(content) || /\s$/.test(content)) return;
                return {
                  type: 'inlineMath',
                  raw: match[0],
                  text: content,
                  displayMode: false
                };
              }
            },
            renderer(token) {
              if (typeof window.katex !== 'undefined') {
                try {
                  return '<span class="katex-inline ltr-isolate" dir="ltr">' +
                         window.katex.renderToString(token.text, { displayMode: !!token.displayMode, throwOnError: false }) +
                         '</span>';
                } catch (e) {}
              }
              return '<span class="katex-inline ltr-isolate" dir="ltr">' + escapeHtml(token.text) + '</span>';
            }
          }
        ],
        renderer: {
          heading(t) {
            const html = window.marked.Renderer.prototype.heading.call(this, t);
            const text = (typeof t === 'object' && t !== null) ? (t.text || t.raw || '') : String(t || '');
            const hasPersian = PERSIAN_CHAR_REGEX.test(text);
            let attrs = ` dir="${hasPersian ? 'rtl' : 'ltr'}"`;
            if (t.blockId !== undefined) attrs += ` data-block="${t.blockId}"`;
            if (t.line !== undefined) attrs += ` data-line="${t.line}"`;
            return attrs ? html.replace(/^<h([1-6])/, `<h$1${attrs}`) : html;
          },
          table(t) {
            const html = window.marked.Renderer.prototype.table.call(this, t);
            let attrs = '';
            if (t.blockId !== undefined) attrs += ` data-block="${t.blockId}"`;
            if (t.line !== undefined) attrs += ` data-line="${t.line}"`;
            return attrs ? html.replace(/^<table/, `<table${attrs}`) : html;
          },
          code(token, lang) {
            const codeText = (typeof token === 'object' && token !== null) ? (token.text || '') : (token || '');
            const codeLang = ((typeof token === 'object' && token !== null ? token.lang : lang) || '').trim().toLowerCase();
            const blockId = (typeof token === 'object' && token !== null) ? token.blockId : undefined;
            const line = (typeof token === 'object' && token !== null) ? token.line : undefined;

            if (codeLang === 'mermaid') {
              let attrs = '';
              if (blockId !== undefined) attrs += ` data-block="${blockId}"`;
              if (line !== undefined) attrs += ` data-line="${line}"`;
              let renderedText = codeText;
              const isBT = (typeof convertConfig !== 'undefined' && convertConfig.mermaid_bt);
              if (isBT) {
                renderedText = renderedText.replace(/^(graph|flowchart)\s+(TD|TB)\b/gmi, '$1 BT')
                                           .replace(/^(graph|flowchart)\s*$/gmi, '$1 BT');
              }
              const rawAttr = ` data-mermaid-raw="${encodeURIComponent(codeText)}"`;
              return `<div class="mermaid-wrap"${attrs}${rawAttr}>` +
                     `<div class="mermaid-actions">` +
                     `<button type="button" class="mermaid-action-btn btn-copy-mermaid" title="Copy high-res image to clipboard (Ctrl+V into Telegram, WhatsApp, Word)">` +
                     `<span class="btn-icon">📋</span> <span class="btn-text">Copy Image</span>` +
                     `</button>` +
                     `<button type="button" class="mermaid-action-btn btn-save-mermaid" title="Save image as PNG file">` +
                     `<span class="btn-icon">💾</span> <span class="btn-text">Save PNG</span>` +
                     `</button>` +
                     `</div>` +
                     `<pre class="mermaid">${escapeHtml(renderedText)}</pre>` +
                     `</div>`;
            }

            if (codeLang === 'math' || codeLang === 'latex' || codeLang === 'katex') {
              let attrs = '';
              if (blockId !== undefined) attrs += ` data-block="${blockId}"`;
              if (line !== undefined) attrs += ` data-line="${line}"`;
              if (typeof window.katex !== 'undefined') {
                try {
                  return `<div class="katex-display ltr-isolate" dir="ltr"${attrs}>` +
                         window.katex.renderToString(codeText, { displayMode: true, throwOnError: false }) +
                         `</div>\n`;
                } catch (e) {}
              }
              return `<div class="katex-display ltr-isolate" dir="ltr"${attrs}>${escapeHtml(codeText)}</div>\n`;
            }

            const html = window.marked.Renderer.prototype.code.call(this, token, lang);
            let attrs = '';
            if (blockId !== undefined) attrs += ` data-block="${blockId}"`;
            if (line !== undefined) attrs += ` data-line="${line}"`;
            return attrs ? html.replace(/^<pre/, `<pre${attrs}`) : html;
          },
          blockquote(t) {
            const html = window.marked.Renderer.prototype.blockquote.call(this, t);
            const text = (typeof t === 'object' && t !== null) ? (t.text || t.raw || '') : String(t || '');
            const hasPersian = PERSIAN_CHAR_REGEX.test(text);
            let attrs = ` dir="${hasPersian ? 'rtl' : 'ltr'}"`;
            if (t.blockId !== undefined) attrs += ` data-block="${t.blockId}"`;
            if (t.line !== undefined) attrs += ` data-line="${t.line}"`;
            return attrs ? html.replace(/^<blockquote/, `<blockquote${attrs}`) : html;
          },
          hr(t) {
            const html = window.marked.Renderer.prototype.hr.call(this, t);
            let attrs = '';
            if (t.blockId !== undefined) attrs += ` data-block="${t.blockId}"`;
            if (t.line !== undefined) attrs += ` data-line="${t.line}"`;
            return attrs ? html.replace(/^<hr/, `<hr${attrs}`) : html;
          },
          paragraph(t) {
            const html = window.marked.Renderer.prototype.paragraph.call(this, t);
            const text = (typeof t === 'object' && t !== null) ? (t.text || t.raw || '') : String(t || '');
            const hasPersian = PERSIAN_CHAR_REGEX.test(text);
            let attrs = ` dir="${hasPersian ? 'rtl' : 'ltr'}"`;
            if (t.blockId !== undefined) attrs += ` data-block="${t.blockId}"`;
            if (t.line !== undefined) attrs += ` data-line="${t.line}"`;
            return attrs ? html.replace(/^<p/, `<p${attrs}`) : html;
          },
          list(t) {
            const html = window.marked.Renderer.prototype.list.call(this, t);
            let attrs = '';
            if (t.blockId !== undefined) attrs += ` data-block="${t.blockId}"`;
            if (t.line !== undefined) attrs += ` data-line="${t.line}"`;
            return attrs ? html.replace(/^<(ul|ol)/, `<$1${attrs}`) : html;
          },
          image(t) {
            const html = window.marked.Renderer.prototype.image.call(this, t);
            let attrs = '';
            if (t.blockId !== undefined) attrs += ` data-block="${t.blockId}"`;
            if (t.line !== undefined) attrs += ` data-line="${t.line}"`;
            return attrs ? html.replace(/^<img/, `<img${attrs}`) : html;
          },
          html(t) {
            // Raw HTML is escaped: the preview must never execute document-supplied
            // markup (the page is bridged to native pywebview APIs).
            const raw = (typeof t === 'object' && t !== null) ? (t.text || t.raw || '') : String(t || '');
            const escaped = escapeHtml(raw);
            if (t && t.block) {
              let attrs = '';
              if (t.blockId !== undefined) attrs += ` data-block="${t.blockId}"`;
              if (t.line !== undefined) attrs += ` data-line="${t.line}"`;
              return `<div${attrs}>${escaped}</div>\n`;
            }
            return escaped;
          }
        }
      });
    }

    // --- Undo / Redo History Stack ---
    const historyStack = [];
    let historyIndex = -1;
    let isHistoryUpdating = false;
    let historyTimer = null;
    const MAX_HISTORY = 120;

    function pushHistory() {
      if (isHistoryUpdating) return;
      const currentText = textarea.value;
      const selStart = textarea.selectionStart;
      const selEnd = textarea.selectionEnd;

      if (historyIndex >= 0 && historyStack[historyIndex].text === currentText) {
        return;
      }

      if (historyIndex < historyStack.length - 1) {
        historyStack.splice(historyIndex + 1);
      }

      historyStack.push({ text: currentText, start: selStart, end: selEnd });
      if (historyStack.length > MAX_HISTORY) {
        historyStack.shift();
      }
      historyIndex = historyStack.length - 1;
    }

    function undo() {
      if (historyIndex > 0) {
        isHistoryUpdating = true;
        historyIndex--;
        const state = historyStack[historyIndex];
        textarea.value = state.text;
        textarea.setSelectionRange(state.start, state.end);
        updatePreview();
        setSavedStatus(false);
        isHistoryUpdating = false;
      }
    }

    function redo() {
      if (historyIndex < historyStack.length - 1) {
        isHistoryUpdating = true;
        historyIndex++;
        const state = historyStack[historyIndex];
        textarea.value = state.text;
        textarea.setSelectionRange(state.start, state.end);
        updatePreview();
        setSavedStatus(false);
        isHistoryUpdating = false;
      }
    }

    function showToast(msg, isSuccess = true) {
      toast.textContent = msg;
      toast.style.background = isSuccess ? '#10b981' : '#ef4444';
      toast.classList.add('show');
      setTimeout(() => toast.classList.remove('show'), 2200);
    }

    function setSavedStatus(saved, justSaved = false) {
      isDirty = !saved;
      try {
        const api = window.pywebview && window.pywebview.api;
        if (api && typeof api.set_dirty === 'function') {
          api.set_dirty(isDirty);
        }
      } catch (e) {}
      if (btnSave) {
        if (saved) {
          btnSave.className = "btn btn-save is-saved" + (justSaved ? " just-saved" : "");
          btnSave.innerHTML = '<span class="save-check">✓</span> <span>Saved</span>';
          btnSave.title = "All changes saved (Ctrl+S)";
          if (justSaved) {
            setTimeout(() => {
              if (!isDirty && btnSave) {
                btnSave.classList.remove('just-saved');
              }
            }, 1200);
          }
        } else {
          btnSave.className = "btn btn-save is-unsaved";
          btnSave.innerHTML = '<span class="save-dot">●</span> <span>Save *</span>';
          btnSave.title = "Save changes (Ctrl+S) - Unsaved edits";
        }
      }
    }

    function escapeHtml(text) {
      const div = document.createElement('div');
      div.textContent = text;
      return div.innerHTML;
    }

    // Process GitHub callouts and badges (preserving data-block and data-line markers)
    function enhanceMarkdownHTML(html) {
      if (!html) return "";

      const calloutConfig = {
        NOTE: { cls: 'callout-note', title: 'ℹ️ Note' },
        INFO: { cls: 'callout-note', title: 'ℹ️ Note' },
        TIP: { cls: 'callout-tip', title: '💡 Tip' },
        WARNING: { cls: 'callout-warning', title: '⚠️ Warning' },
        CAUTION: { cls: 'callout-caution', title: '🛑 Caution' },
        DANGER: { cls: 'callout-caution', title: '🛑 Caution' },
        IMPORTANT: { cls: 'callout-important', title: '🟣 Important' }
      };

      if (html.includes('[!')) {
        const container = document.createElement('div');
        container.innerHTML = html;

        const blockquotes = container.querySelectorAll('blockquote');
        blockquotes.forEach(bq => {
          const firstP = bq.firstElementChild;
          if (!firstP || firstP.tagName !== 'P') return;

          const m = firstP.innerHTML.match(/^\s*\[!(NOTE|INFO|TIP|WARNING|CAUTION|DANGER|IMPORTANT)\](?:\s*<br\s*\/?>)?\s*([\s\S]*)$/i);
          if (!m) return;

          const typeKey = m[1].toUpperCase();
          const cfg = calloutConfig[typeKey] || calloutConfig.NOTE;
          const rest = m[2].trim();

          if (rest) {
            firstP.innerHTML = rest;
          } else {
            firstP.remove();
          }

          const div = document.createElement('div');
          Array.from(bq.attributes).forEach(attr => div.setAttribute(attr.name, attr.value));
          div.className = ('callout ' + cfg.cls + ' ' + (div.className || '')).trim();

          const titleDiv = document.createElement('div');
          titleDiv.className = 'callout-title';
          titleDiv.innerHTML = cfg.title;
          div.appendChild(titleDiv);

          while (bq.firstChild) {
            div.appendChild(bq.firstChild);
          }

          bq.replaceWith(div);
        });

        html = container.innerHTML;
      }

      html = html.replace(/\[(اولویت اول|مهم|ضروری|تکمیل|پیشنهادی|NEW|DONE|FIXED|IMPORTANT|NOTE)\]/g, '<span class="badge-pill">$1</span>');

      return html;
    }

    function normalizeMarkdownMedia(md) {
      if (!md) return "";
      return md.replace(/(!?\[[^\]]*\])\(([^)\r\n]+)\)/g, (match, prefix, inner) => {
        const trimmed = inner.trim();
        if (trimmed.startsWith('<')) return match;
        const titleMatch = trimmed.match(/\s+(["'][^"']*["'])$/);
        const url = titleMatch ? trimmed.slice(0, titleMatch.index).trim() : trimmed;
        const title = titleMatch ? ' ' + titleMatch[1] : '';
        if (url.includes(' ') && !url.startsWith('<')) {
          return `${prefix}(<${url}>${title})`;
        }
        return match;
      });
    }

    const imageCache = new Map();
    async function resolvePreviewImages() {
      const api = window.pywebview && window.pywebview.api;
      if (!api || typeof api.get_image_data_uri !== 'function') return;
      const imgs = preview.querySelectorAll('img');
      if (!imgs.length) return;

      for (const img of imgs) {
        const rawSrc = img.getAttribute('src');
        if (!rawSrc || rawSrc.startsWith('data:') || rawSrc.startsWith('http://') || rawSrc.startsWith('https://')) {
          continue;
        }
        let cleanSrc = rawSrc;
        try {
          cleanSrc = decodeURIComponent(rawSrc);
        } catch (e) {}

        if (imageCache.has(cleanSrc)) {
          img.src = imageCache.get(cleanSrc);
        } else {
          try {
            const res = await api.get_image_data_uri(cleanSrc);
            if (res && res.success && res.data_uri) {
              imageCache.set(cleanSrc, res.data_uri);
              if (img.isConnected) {
                img.src = res.data_uri;
              }
            }
          } catch (err) {
            console.warn("Failed to load local image:", cleanSrc, err);
          }
        }
      }
    }

    function initMermaid(theme, fontSize) {
      if (!window.mermaid) return;
      const isDark = (theme || document.body.getAttribute('data-theme')) === 'dark';
      const size = fontSize || (typeof convertConfig !== 'undefined' && convertConfig.mermaid_font_size ? convertConfig.mermaid_font_size : 18);
      document.documentElement.style.setProperty('--mermaid-font-size', `${size}px`);
      window.mermaid.initialize({
        startOnLoad: false,
        theme: isDark ? 'dark' : 'neutral',
        fontFamily: 'var(--font-persian), "Segoe UI", Tahoma, sans-serif',
        flowchart: { curve: 'basis', htmlLabels: true },
        themeVariables: isDark ? {
          darkMode: true,
          fontSize: `${size}px`,
          background: '#090d16',
          primaryColor: '#1e293b',
          primaryBorderColor: '#38bdf8',
          primaryTextColor: '#f8fafc',
          lineColor: '#94a3b8',
          secondaryColor: '#0f172a',
          tertiaryColor: '#334155'
        } : {
          darkMode: false,
          fontSize: `${size}px`,
          background: '#ffffff',
          primaryColor: '#e0f2fe',
          primaryBorderColor: '#0284c7',
          primaryTextColor: '#0f172a',
          lineColor: '#475569',
          secondaryColor: '#f1f5f9',
          tertiaryColor: '#f8fafc'
        }
      });
    }

    let isMermaidLoading = false;
    async function ensureMermaidLoaded() {
      if (window.mermaid) return true;
      if (isMermaidLoading) return false;
      const api = window.pywebview && window.pywebview.api;
      if (!api || typeof api.get_mermaid_code !== 'function') return false;
      isMermaidLoading = true;
      try {
        const code = await api.get_mermaid_code();
        if (code) {
          const s = document.createElement('script');
          s.textContent = code;
          document.head.appendChild(s);
          initMermaid();
          isMermaidLoading = false;
          return typeof window.mermaid !== 'undefined';
        }
      } catch (err) {
        console.warn("Failed to dynamically load Mermaid:", err);
      }
      isMermaidLoading = false;
      return false;
    }

    let mermaidRenderId = 0;
    async function renderMermaidDiagrams() {
      const nodes = Array.from(preview.querySelectorAll('.mermaid:not([data-processed="true"])'));
      if (!nodes.length) return;

      if (!window.mermaid) {
        const loaded = await ensureMermaidLoaded();
        if (!loaded) return;
      }

      const curId = ++mermaidRenderId;
      try {
        await window.mermaid.run({
          nodes: nodes,
          suppressErrors: true
        });
        if (curId === mermaidRenderId) {
          recomputeBlocks();
        }
      } catch (err) {
        // Suppress syntax errors during active editing
      }
    }

    function applyDirectionToElements() {
      // Paragraphs, headings, list items, blockquotes, callouts:
      // Any block with even one Persian/Arabic character is RTL, otherwise LTR.
      const blocks = preview.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li, blockquote, .callout');
      blocks.forEach((el) => {
        const hasPersian = PERSIAN_CHAR_REGEX.test(el.textContent || '');
        el.setAttribute('dir', hasPersian ? 'rtl' : 'ltr');
      });

      // List containers: if any child item contains Persian, container is RTL
      const lists = preview.querySelectorAll('ul, ol');
      lists.forEach((list) => {
        const hasPersian = PERSIAN_CHAR_REGEX.test(list.textContent || '');
        list.setAttribute('dir', hasPersian ? 'rtl' : 'ltr');
      });

      // Tables & cells
      const tables = preview.querySelectorAll('table');
      tables.forEach((table) => {
        const hasPersian = PERSIAN_CHAR_REGEX.test(table.textContent || '');
        table.setAttribute('dir', hasPersian ? 'rtl' : 'ltr');
        table.querySelectorAll('th, td').forEach((cell) => {
          const cellHasPersian = PERSIAN_CHAR_REGEX.test(cell.textContent || '');
          cell.setAttribute('dir', cellHasPersian ? 'rtl' : 'ltr');
        });
      });

      // Ensure all KaTeX math containers maintain strict LTR isolation
      preview.querySelectorAll('.katex-display, .katex-inline, .katex').forEach((el) => {
        el.setAttribute('dir', 'ltr');
      });
    }

    let activeInlineEditor = null;

    function getBlockBadgeLabel(blockData, blockEl) {
      if (!blockData) return 'Markdown';
      if ((blockEl && blockEl.classList.contains('mermaid-wrap')) || blockData.lang === 'mermaid') {
        return 'Mermaid Diagram';
      }
      if (blockData.type === 'blockMath' || ['math', 'latex', 'katex'].includes(blockData.lang)) {
        return 'LaTeX Math';
      }
      if (blockData.type === 'code') {
        return blockData.lang ? `Code (${blockData.lang})` : 'Code Block';
      }
      if (blockData.type === 'table') return 'Table';
      if (blockEl && blockEl.classList.contains('callout')) return 'Callout';
      if (blockData.type === 'blockquote') return 'Blockquote';
      if (blockData.type === 'heading') return 'Heading';
      if (blockData.type === 'list') return 'List';
      if (blockData.type === 'hr') return 'Divider';
      return 'Paragraph';
    }

    function autoResizeInlineEditor(inputEl) {
      if (!inputEl) return;
      inputEl.style.height = 'auto';
      const targetH = Math.max(44, inputEl.scrollHeight + 2);
      inputEl.style.height = targetH + 'px';
    }

    function commitActiveInlineEditor() {
      if (!activeInlineEditor || activeInlineEditor.isClosing) return;
      activeInlineEditor.isClosing = true;
      const { blockData, blockEl, wrapEl, inputEl, originalText } = activeInlineEditor;
      const newVal = inputEl.value.replace(/\r\n/g, '\n');

      if (wrapEl && wrapEl.parentNode) {
        wrapEl.parentNode.removeChild(wrapEl);
      }
      if (blockEl) {
        blockEl.style.display = '';
      }
      activeInlineEditor = null;

      if (newVal === originalText) {
        recomputeBlocks();
        return;
      }

      const fullText = textarea.value;
      let start = blockData.charStart;
      let end = blockData.charEnd;
      let replacement = newVal.replace(/\n+$/, '');

      if (!replacement.trim()) {
        if (end < fullText.length) {
          while (end < fullText.length && (fullText[end] === '\n' || fullText[end] === '\r')) {
            end++;
          }
        } else {
          while (start > 0 && (fullText[start - 1] === '\n' || fullText[start - 1] === '\r')) {
            start--;
          }
        }
        replacement = '';
      }

      textarea.value = fullText.slice(0, start) + replacement + fullText.slice(end);
      const newCursorPos = start + replacement.length;
      textarea.setSelectionRange(newCursorPos, newCursorPos);

      setSavedStatus(false);
      updatePreview(true);
      pushHistory();
    }

    function cancelActiveInlineEditor() {
      if (!activeInlineEditor || activeInlineEditor.isClosing) return;
      activeInlineEditor.isClosing = true;
      const { blockEl, wrapEl } = activeInlineEditor;
      if (wrapEl && wrapEl.parentNode) {
        wrapEl.parentNode.removeChild(wrapEl);
      }
      if (blockEl) {
        blockEl.style.display = '';
      }
      activeInlineEditor = null;
      recomputeBlocks();
    }

    function openInlineBlockEditor(blockEl, event) {
      if (!blockEl) return;
      if (activeInlineEditor) {
        if (activeInlineEditor.wrapEl && activeInlineEditor.wrapEl.contains(blockEl)) return;
        commitActiveInlineEditor();
        const blockIdStr = blockEl.getAttribute('data-block');
        if (blockIdStr !== null) {
          blockEl = preview.querySelector(`[data-block="${blockIdStr}"]`);
        }
        if (!blockEl) return;
      }

      const blockId = parseInt(blockEl.getAttribute('data-block'), 10);
      if (isNaN(blockId) || !blockTokensData[blockId]) return;
      const blockData = blockTokensData[blockId];
      if (blockData.charStart === undefined || blockData.charEnd === undefined) return;

      let targetSelection = null;
      const rawSource = blockData.sourceRaw.replace(/\r\n/g, '\n');

      const clickedKatex = (event && event.target && event.target.closest) ? event.target.closest('.katex-inline') : null;
      if (clickedKatex && blockEl.contains(clickedKatex)) {
        const allInlineKatex = Array.from(blockEl.querySelectorAll('.katex-inline'));
        const kIdx = allInlineKatex.indexOf(clickedKatex);
        const mathRegex = /\$\$((?:\\\$|[^\$])+?)\$\$|\$((?:\\\$|[^\$\n])+?)\$/g;
        let m;
        let count = 0;
        while ((m = mathRegex.exec(rawSource)) !== null) {
          if (count === kIdx) {
            const delimLen = m[0].startsWith('$$') ? 2 : 1;
            targetSelection = {
              start: m.index + delimLen,
              end: m.index + m[0].length - delimLen
            };
            break;
          }
          count++;
        }
      }

      if (!targetSelection) {
        const sel = window.getSelection ? window.getSelection() : null;
        const selWord = sel ? sel.toString().trim() : '';
        if (selWord && selWord.length >= 2) {
          const wordIdx = rawSource.indexOf(selWord);
          if (wordIdx !== -1) {
            targetSelection = { start: wordIdx, end: wordIdx + selWord.length };
          }
        }
      }

      if (window.getSelection) {
        try { window.getSelection().removeAllRanges(); } catch (e) {}
      }

      const wrapEl = document.createElement('div');
      wrapEl.className = 'inline-block-editor-wrap';

      const barEl = document.createElement('div');
      barEl.className = 'inline-block-editor-bar';
      barEl.addEventListener('mousedown', (e) => e.preventDefault());

      const badgeEl = document.createElement('span');
      badgeEl.className = 'inline-block-editor-badge';
      badgeEl.textContent = getBlockBadgeLabel(blockData, blockEl);

      const hintEl = document.createElement('span');
      hintEl.className = 'inline-block-editor-hint';
      hintEl.textContent = 'Esc: Cancel  •  Ctrl+Enter / Click outside: Save';

      barEl.appendChild(badgeEl);
      barEl.appendChild(hintEl);

      const inputEl = document.createElement('textarea');
      inputEl.className = 'inline-block-editor';
      const isMonoBlock = ['code', 'table', 'blockMath', 'html'].includes(blockData.type);
      if (isMonoBlock) {
        inputEl.classList.add('is-mono');
      }

      inputEl.value = rawSource;
      const forceLtr = blockData.type === 'code' || blockData.type === 'blockMath';
      const updateInputDir = () => {
        if (forceLtr) {
          inputEl.setAttribute('dir', 'ltr');
        } else {
          const hasPersian = PERSIAN_CHAR_REGEX.test(inputEl.value || '');
          inputEl.setAttribute('dir', hasPersian ? 'rtl' : 'ltr');
        }
      };
      updateInputDir();

      wrapEl.appendChild(barEl);
      wrapEl.appendChild(inputEl);

      blockEl.style.display = 'none';
      blockEl.parentNode.insertBefore(wrapEl, blockEl);

      activeInlineEditor = {
        blockData,
        blockEl,
        wrapEl,
        inputEl,
        originalText: rawSource,
        isClosing: false
      };

      autoResizeInlineEditor(inputEl);
      inputEl.focus({ preventScroll: true });

      if (targetSelection) {
        inputEl.setSelectionRange(targetSelection.start, targetSelection.end);
      } else {
        inputEl.setSelectionRange(rawSource.length, rawSource.length);
      }

      inputEl.addEventListener('input', () => {
        updateInputDir();
        autoResizeInlineEditor(inputEl);
      });

      inputEl.addEventListener('keydown', (e) => {
        const isCtrlOrCmd = (e.ctrlKey || e.metaKey);
        const key = (e.key || '').toLowerCase();
        const code = e.code || '';

        if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          cancelActiveInlineEditor();
          return;
        }
        if (e.key === 'Enter' && (isCtrlOrCmd || (blockData.type === 'heading' && !e.shiftKey))) {
          e.preventDefault();
          e.stopPropagation();
          commitActiveInlineEditor();
          return;
        }
        if (e.key === 'Tab') {
          e.preventDefault();
          const s = inputEl.selectionStart;
          const end = inputEl.selectionEnd;
          inputEl.value = inputEl.value.substring(0, s) + '  ' + inputEl.value.substring(end);
          inputEl.setSelectionRange(s + 2, s + 2);
          autoResizeInlineEditor(inputEl);
          return;
        }
        if (isCtrlOrCmd && (code === 'KeyB' || key === 'b' || key === 'ذ')) {
          e.preventDefault();
          e.stopPropagation();
          const s = inputEl.selectionStart;
          const end = inputEl.selectionEnd;
          const selText = inputEl.value.substring(s, end);
          inputEl.value = inputEl.value.substring(0, s) + '**' + selText + '**' + inputEl.value.substring(end);
          inputEl.setSelectionRange(s + 2, end + 2);
          autoResizeInlineEditor(inputEl);
          return;
        }
        if (isCtrlOrCmd && (code === 'KeyI' || key === 'i' || key === 'ه')) {
          e.preventDefault();
          e.stopPropagation();
          const s = inputEl.selectionStart;
          const end = inputEl.selectionEnd;
          const selText = inputEl.value.substring(s, end);
          inputEl.value = inputEl.value.substring(0, s) + '*' + selText + '*' + inputEl.value.substring(end);
          inputEl.setSelectionRange(s + 1, end + 1);
          autoResizeInlineEditor(inputEl);
          return;
        }
      });

      inputEl.addEventListener('blur', () => {
        commitActiveInlineEditor();
      });

      recomputeBlocks();
    }

    function updatePreview(preservePreviewScroll = false) {
      if (activeInlineEditor && !activeInlineEditor.isClosing) {
        activeInlineEditor.isClosing = true;
        activeInlineEditor = null;
      }
      const savedPreviewScroll = preview.scrollTop;
      const text = textarea.value;
      const normalizedText = normalizeMarkdownMedia(text);
      if (window.marked) {
        try {
          if (typeof window.marked.lexer === 'function' && typeof window.marked.parser === 'function') {
            const tokens = window.marked.lexer(normalizedText);
            const lineStarts = [0];
            for (let c = 0; c < text.length; c++) {
              if (text.charCodeAt(c) === 10) {
                lineStarts.push(c + 1);
              }
            }
            const getLineEndOffset = (lineIdx) => {
              if (lineIdx + 1 < lineStarts.length) {
                let end = lineStarts[lineIdx + 1] - 1;
                if (end > lineStarts[lineIdx] && text.charCodeAt(end - 1) === 13) {
                  end--;
                }
                return end;
              }
              return text.length;
            };

            let line = 0;
            let normSearchPos = 0;
            let blockIndex = 0;
            const blockList = [];
            let curBlock = null;
            let leadingSpace = '';

            for (let i = 0; i < tokens.length; i++) {
              const t = tokens[i];
              const idxInNorm = normalizedText.indexOf(t.raw, normSearchPos);
              if (idxInNorm !== -1) {
                for (let k = normSearchPos; k < idxInNorm; k++) {
                  if (normalizedText.charCodeAt(k) === 10) line++;
                }
                normSearchPos = idxInNorm + t.raw.length;
              }
              const tokenStartLine = line;
              const totalNewlines = (t.raw.match(/\n/g) || []).length;
              line += totalNewlines;

              if (t.type !== 'space' && t.type !== 'def') {
                const trimmedRaw = t.raw.replace(/(?:\r?\n)+$/, '');
                const contentNewlines = (trimmedRaw.match(/\n/g) || []).length;
                const tokenEndLine = tokenStartLine + contentNewlines;
                const charStart = lineStarts[Math.min(tokenStartLine, lineStarts.length - 1)] || 0;
                const charEnd = getLineEndOffset(Math.min(tokenEndLine, lineStarts.length - 1));

                t.blockId = blockIndex;
                t.line = tokenStartLine;
                curBlock = {
                  id: blockIndex,
                  type: t.type,
                  lang: (t.lang || '').trim().toLowerCase(),
                  charStart: charStart,
                  charEnd: charEnd,
                  sourceRaw: text.slice(charStart, charEnd),
                  raw: leadingSpace + t.raw
                };
                leadingSpace = '';
                blockList.push(curBlock);
                blockIndex++;
              } else if (curBlock) {
                curBlock.raw += t.raw;
              } else {
                leadingSpace += t.raw;
              }
            }
            if (leadingSpace && curBlock) {
              curBlock.raw += leadingSpace;
            }
            blockTokensData = blockList;

            const rawHtml = window.marked.parser(tokens);
            preview.innerHTML = enhanceMarkdownHTML(rawHtml);
            applyDirectionToElements();
            updateMirrorContent(blockList);
          } else if (typeof window.marked.parse === 'function') {
            const rawHtml = window.marked.parse(normalizedText);
            preview.innerHTML = enhanceMarkdownHTML(rawHtml);
            applyDirectionToElements();
          }
        } catch(e) {
          preview.innerHTML = `<pre style="white-space: pre-wrap;">${escapeHtml(text)}</pre>`;
        }
      } else {
        preview.innerText = text;
        const hasPersian = PERSIAN_CHAR_REGEX.test(text || '');
        preview.setAttribute('dir', hasPersian ? 'rtl' : 'ltr');
      }
      resolvePreviewImages();
      renderMermaidDiagrams();
      if (searchInput && searchInput.value) {
        highlightPreview(searchInput.value, currentMatchIndex);
      }
      initTableResizers();
      updateStats();
      recomputeBlocks();
      if (preservePreviewScroll === true || activeScrollSource === 'preview') {
        preview.scrollTop = savedPreviewScroll;
        syncEditorFromPreview();
      } else {
        syncPreviewToEditor();
      }
    }

    function initTableResizers() {
      const tables = preview.querySelectorAll('table');
      tables.forEach((table, tableIdx) => {
        const theadThs = table.querySelectorAll('thead th');
        const headers = theadThs.length ? Array.from(theadThs) : Array.from(table.querySelectorAll('tr:first-child th'));
        if (!headers.length) return;

        let hasCustom = false;
        headers.forEach((th, colIdx) => {
          const key = `tbl_${tableIdx}_col_${colIdx}`;
          if (tableWidths[key]) {
            th.style.width = tableWidths[key] + 'px';
            hasCustom = true;
          }
        });
        if (hasCustom) {
          table.style.tableLayout = 'fixed';
        }

        headers.forEach((th, colIdx) => {
          if (th.querySelector('.table-col-resizer')) return;

          const resizer = document.createElement('div');
          resizer.className = 'table-col-resizer';
          resizer.title = 'Drag to resize column (Double-click to reset)';

          resizer.addEventListener('pointerdown', (e) => {
            e.preventDefault();
            e.stopPropagation();

            const isRtl = window.getComputedStyle(th).direction === 'rtl';
            const startX = e.clientX;
            const startWidth = th.getBoundingClientRect().width;

            table.style.tableLayout = 'fixed';
            headers.forEach((h, idx) => {
              const key = `tbl_${tableIdx}_col_${idx}`;
              if (!tableWidths[key]) {
                const currentW = Math.round(h.getBoundingClientRect().width);
                h.style.width = currentW + 'px';
                tableWidths[key] = currentW;
              }
            });

            resizer.classList.add('is-resizing');
            document.body.style.cursor = 'col-resize';
            document.body.style.userSelect = 'none';

            function onPointerMove(moveEvent) {
              const diff = moveEvent.clientX - startX;
              const delta = isRtl ? -diff : diff;
              const newWidth = Math.max(35, Math.round(startWidth + delta));
              th.style.width = newWidth + 'px';
              tableWidths[`tbl_${tableIdx}_col_${colIdx}`] = newWidth;
            }

            function onPointerUp() {
              resizer.classList.remove('is-resizing');
              document.body.style.cursor = '';
              document.body.style.userSelect = '';
              window.removeEventListener('pointermove', onPointerMove);
              window.removeEventListener('pointerup', onPointerUp);
              window.removeEventListener('pointercancel', onPointerUp);
            }

            window.addEventListener('pointermove', onPointerMove);
            window.addEventListener('pointerup', onPointerUp);
            window.addEventListener('pointercancel', onPointerUp);
          });

          resizer.addEventListener('dblclick', (e) => {
            e.preventDefault();
            e.stopPropagation();
            delete tableWidths[`tbl_${tableIdx}_col_${colIdx}`];
            th.style.width = '';
            const hasRemaining = headers.some((h, idx) => tableWidths[`tbl_${tableIdx}_col_${idx}`]);
            if (!hasRemaining) {
              table.style.tableLayout = '';
              headers.forEach((h, idx) => {
                h.style.width = '';
                delete tableWidths[`tbl_${tableIdx}_col_${idx}`];
              });
            }
          });

          th.appendChild(resizer);
        });
      });
    }

    function updateStats() {
      const text = textarea.value;
      const chars = text.length;
      const words = text.trim() ? text.trim().split(/\s+/).length : 0;
      const lines = text.split('\n').length;

      statChars.textContent = `Characters: ${chars.toLocaleString('en-US')}`;
      statWords.textContent = `Words: ${words.toLocaleString('en-US')}`;
      statLines.textContent = `Lines: ${lines.toLocaleString('en-US')}`;
    }

    textarea.addEventListener('input', (e) => {
      setSavedStatus(false);
      clearTimeout(debounceTimer);
      debounceTimer = setTimeout(updatePreview, 120);

      if (searchInput && searchInput.value) {
        clearTimeout(searchDebounceTimer);
        searchDebounceTimer = setTimeout(() => performSearch(false), 200);
      }

      clearTimeout(historyTimer);
      if (e.inputType === 'insertParagraph' || e.data === ' ' || e.data === '\n') {
        pushHistory();
      } else {
        historyTimer = setTimeout(pushHistory, 350);
      }
    });

    // Formatting insertion helper without inserting any Persian placeholder
    function insertFormatting(prefix, suffix = '', defaultText = '') {
      const start = textarea.selectionStart;
      const end = textarea.selectionEnd;
      const val = textarea.value;
      const selected = val.substring(start, end) || defaultText;

      const replacement = prefix + selected + suffix;
      textarea.value = val.substring(0, start) + replacement + val.substring(end);
      
      const newCursor = start + prefix.length + selected.length;
      textarea.setSelectionRange(newCursor, newCursor);
      textarea.focus();
      setSavedStatus(false);
      updatePreview();
      pushHistory();
    }

    function insertLink() {
      const start = textarea.selectionStart;
      const end = textarea.selectionEnd;
      const val = textarea.value;
      const selected = val.substring(start, end).trim();

      if (/^https?:\/\//i.test(selected)) {
        const linkText = 'Link';
        const replacement = `[${linkText}](${selected})`;
        textarea.value = val.substring(0, start) + replacement + val.substring(end);
        textarea.setSelectionRange(start + 1, start + 1 + linkText.length);
      } else {
        const linkText = selected || 'Link';
        const linkUrl = 'https://';
        const replacement = `[${linkText}](${linkUrl})`;
        textarea.value = val.substring(0, start) + replacement + val.substring(end);
        const urlStart = start + linkText.length + 3;
        const urlEnd = urlStart + linkUrl.length;
        textarea.setSelectionRange(urlStart, urlEnd);
      }
      textarea.focus();
      setSavedStatus(false);
      updatePreview();
      pushHistory();
    }

    async function insertImage() {
      const start = textarea.selectionStart;
      const end = textarea.selectionEnd;
      const val = textarea.value;
      const selected = val.substring(start, end).trim();

      const api = window.pywebview && window.pywebview.api;
      if (api && typeof api.pick_image_file === 'function') {
        try {
          const res = await api.pick_image_file();
          if (res && res.success && res.path) {
            const alt = selected || res.name || 'Image';
            const cleanPath = (res.path.includes(' ') && !res.path.startsWith('<')) ? `<${res.path}>` : res.path;
            const prefixNewline = (start > 0 && val[start - 1] !== '\n') ? '\n\n' : '';
            const suffixNewline = (end < val.length && val[end] !== '\n') ? '\n\n' : '';
            const imgMd = `${prefixNewline}![${alt}](${cleanPath})${suffixNewline}`;
            textarea.value = val.substring(0, start) + imgMd + val.substring(end);
            const cursor = start + imgMd.length;
            textarea.setSelectionRange(cursor, cursor);
            textarea.focus();
            setSavedStatus(false);
            updatePreview();
            pushHistory();
            return;
          }
          if (res && res.cancelled) {
            textarea.focus();
            return;
          }
        } catch (err) {
          console.warn("Image file picker failed, fallback to placeholder:", err);
        }
      }

      const alt = selected || 'Image Alt';
      const prefixNewline = (start > 0 && val[start - 1] !== '\n') ? '\n\n' : '';
      const suffixNewline = (end < val.length && val[end] !== '\n') ? '\n\n' : '';
      const imgMd = `${prefixNewline}![${alt}](image.png)${suffixNewline}`;
      textarea.value = val.substring(0, start) + imgMd + val.substring(end);
      const pathStart = start + prefixNewline.length + alt.length + 4;
      const pathEnd = pathStart + 9;
      textarea.setSelectionRange(pathStart, pathEnd);
      textarea.focus();
      setSavedStatus(false);
      updatePreview();
      pushHistory();
    }

    // Toolbar button clicks
    document.querySelectorAll('.tool-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        const action = btn.getAttribute('data-action');
        switch (action) {
          case 'undo': undo(); break;
          case 'redo': redo(); break;
          case 'h1': insertFormatting('# ', '', ''); break;
          case 'h2': insertFormatting('## ', '', ''); break;
          case 'h3': insertFormatting('### ', '', ''); break;
          case 'bold': insertFormatting('**', '**', ''); break;
          case 'italic': insertFormatting('*', '*', ''); break;
          case 'strike': insertFormatting('~~', '~~', ''); break;
          case 'link': insertLink(); break;
          case 'image': insertImage(); break;
          case 'code-inline': insertFormatting('`', '`', ''); break;
          case 'code-block': insertFormatting('\n```\n', '\n```\n', ''); break;
          case 'quote': insertFormatting('> ', '', ''); break;
          case 'callout-note': insertFormatting('> [!NOTE]\n> ', '', ''); break;
          case 'callout-tip': insertFormatting('> [!TIP]\n> ', '', ''); break;
          case 'callout-important': insertFormatting('> [!IMPORTANT]\n> ', '', ''); break;
          case 'callout-warning': insertFormatting('> [!WARNING]\n> ', '', ''); break;
          case 'callout-caution': insertFormatting('> [!CAUTION]\n> ', '', ''); break;
          case 'bullet': insertFormatting('- ', '', ''); break;
          case 'number': insertFormatting('1. ', '', ''); break;
          case 'task': insertFormatting('- [ ] ', '', ''); break;
          case 'table':
            insertFormatting('\n| Header 1 | Header 2 |\n| :--- | :--- |\n| Item 1 | Item 2 |\n');
            break;
          case 'hr': insertFormatting('\n---\n'); break;
        }
      });
    });

    // Keyboard shortcuts
    window.addEventListener('keydown', (e) => {
      const isCtrlOrCmd = (e.ctrlKey || e.metaKey);
      const key = (e.key || '').toLowerCase();
      const code = e.code || '';
      const active = document.activeElement;
      const isInlineEditor = Boolean(active && active.classList && active.classList.contains('inline-block-editor'));

      // Ctrl + A -> Select all within preview pane when focused on preview (but not inside inline block editor)
      if (isCtrlOrCmd && (code === 'KeyA' || key === 'a' || key === 'ش')) {
        if (isInlineEditor) return;
        const sel = window.getSelection();
        const isInPreview = active === preview || preview.contains(active) || (sel && sel.rangeCount > 0 && (preview.contains(sel.anchorNode) || preview.contains(sel.focusNode)));
        if (isInPreview && active !== textarea && (!active || (!active.closest('#search-box-wrapper') && !active.closest('#replace-box-wrapper')))) {
          e.preventDefault();
          const range = document.createRange();
          range.selectNodeContents(preview);
          sel.removeAllRanges();
          sel.addRange(range);
          return;
        }
      }

      // Ctrl + F -> Focus search box
      if (isCtrlOrCmd && (code === 'KeyF' || key === 'f' || key === 'ب')) {
        e.preventDefault();
        openSearchBox();
        return;
      }

      // Ctrl + H -> Find & Replace
      if (isCtrlOrCmd && (code === 'KeyH' || key === 'h' || key === 'ا')) {
        e.preventDefault();
        openReplaceBox();
        return;
      }

      // Ctrl + K -> Insert Link
      if (isCtrlOrCmd && (code === 'KeyK' || key === 'k' || key === 'ن')) {
        if (isInlineEditor) return;
        e.preventDefault();
        insertLink();
        return;
      }

      // F3 / Shift + F3 -> Next / Prev search match
      if (e.key === 'F3') {
        e.preventDefault();
        navigateSearch(e.shiftKey ? -1 : 1);
        return;
      }

      // Ctrl + S -> Save
      if (isCtrlOrCmd && (code === 'KeyS' || key === 's' || key === 'س')) {
        e.preventDefault();
        if (activeInlineEditor) commitActiveInlineEditor();
        saveDocument();
        return;
      }

      // Ctrl + R or F5 -> Reload from disk
      if ((isCtrlOrCmd && (code === 'KeyR' || key === 'r' || key === 'ق')) || e.key === 'F5') {
        e.preventDefault();
        if (activeInlineEditor) cancelActiveInlineEditor();
        reloadFromDisk(false);
        return;
      }

      // Ctrl + Z / Ctrl + Shift + Z -> Undo / Redo
      if (isCtrlOrCmd && (code === 'KeyZ' || key === 'z' || key === 'ظ')) {
        if (isInlineEditor) return;
        e.preventDefault();
        if (e.shiftKey) {
          redo();
        } else {
          undo();
        }
        return;
      }

      // Ctrl + Y -> Redo
      if (isCtrlOrCmd && (code === 'KeyY' || key === 'y' || key === 'غ')) {
        if (isInlineEditor) return;
        e.preventDefault();
        redo();
        return;
      }

      // Alt + D -> Toggle Direction & Layout
      if (e.altKey && (code === 'KeyD' || key === 'd' || key === 'ی')) {
        e.preventDefault();
        toggleDirection();
        return;
      }

      // Ctrl + Plus / Equal -> Zoom In
      if (isCtrlOrCmd && (code === 'Equal' || code === 'NumpadAdd' || key === '=' || key === '+')) {
        e.preventDefault();
        zoomIn();
        return;
      }

      // Ctrl + Minus -> Zoom Out
      if (isCtrlOrCmd && (code === 'Minus' || code === 'NumpadSubtract' || key === '-')) {
        e.preventDefault();
        zoomOut();
        return;
      }

      // Ctrl + 0 -> Reset Zoom
      if (isCtrlOrCmd && (code === 'Digit0' || code === 'Numpad0' || key === '0')) {
        e.preventDefault();
        resetZoom();
        return;
      }
    });

    // Show confirmation toast when copying rendered text from preview pane
    document.addEventListener('copy', () => {
      const sel = window.getSelection();
      if (sel && !sel.isCollapsed && (preview.contains(sel.anchorNode) || preview.contains(sel.focusNode))) {
        showToast("📋 Copied to clipboard", true);
      }
    });

    textarea.addEventListener('keydown', (e) => {
      const isCtrlOrCmd = (e.ctrlKey || e.metaKey);
      const key = (e.key || '').toLowerCase();
      const code = e.code || '';

      // Ctrl + B -> Bold
      if (isCtrlOrCmd && (code === 'KeyB' || key === 'b' || key === 'ذ')) {
        e.preventDefault();
        insertFormatting('**', '**', '');
        return;
      }

      // Ctrl + I -> Italic
      if (isCtrlOrCmd && (code === 'KeyI' || key === 'i' || key === 'ه')) {
        e.preventDefault();
        insertFormatting('*', '*', '');
        return;
      }

      // Tab key -> 2 spaces
      if (e.key === 'Tab') {
        e.preventDefault();
        insertFormatting('  ', '');
        return;
      }
    });

    // Direction & Layout Toggle: Swaps Editor to Right in RTL, Left in LTR
    function setDirection(rtl) {
      isRTL = rtl;
      textarea.style.direction = isRTL ? 'rtl' : 'ltr';
      textarea.style.textAlign = isRTL ? 'start' : 'left';
      preview.style.direction = isRTL ? 'rtl' : 'ltr';
      preview.style.textAlign = isRTL ? 'right' : 'left';
      preview.setAttribute('dir', isRTL ? 'rtl' : 'ltr');

      if (isRTL) {
        workspace.classList.add('rtl-layout');
        btnDirToggle.classList.add('active');
        btnDirToggle.title = 'RTL Layout & Direction: Active (Alt+D to switch to LTR)';
        btnDirToggle.setAttribute('aria-pressed', 'true');
      } else {
        workspace.classList.remove('rtl-layout');
        btnDirToggle.classList.remove('active');
        btnDirToggle.title = 'RTL Layout & Direction: Inactive (Alt+D to switch to RTL)';
        btnDirToggle.setAttribute('aria-pressed', 'false');
      }

      statDir.textContent = isRTL ? 'Direction: RTL (Editor on Right)' : 'Direction: LTR (Editor on Left)';
    }

    function toggleDirection() {
      setDirection(!isRTL);
    }
    btnDirToggle.addEventListener('click', toggleDirection);

    // View Modes (Independent Toggles)
    const btnModeEditor = document.getElementById('btn-mode-editor');
    const btnModePreview = document.getElementById('btn-mode-preview');

    let isEditorVisible = false;
    let isPreviewVisible = true;

    function setViewMode(mode) {
      isEditorVisible = mode !== 'preview';
      isPreviewVisible = mode !== 'editor';
      updateViewModeUI();
    }

    function togglePane(pane) {
      if (isEditorVisible && isPreviewVisible) {
        if (pane === 'editor') isEditorVisible = false;
        else isPreviewVisible = false;
      } else {
        isEditorVisible = true;
        isPreviewVisible = true;
      }
      updateViewModeUI();
    }

    function updateViewModeUI() {
      const mode = !isEditorVisible ? 'preview' : !isPreviewVisible ? 'editor' : 'split';

      workspace.className = 'workspace ' + (isRTL ? 'rtl-layout ' : '') + 
        (mode === 'editor' ? 'mode-editor-only' : mode === 'preview' ? 'mode-preview-only' : '');

      btnModeEditor.classList.toggle('active', isEditorVisible);
      btnModePreview.classList.toggle('active', isPreviewVisible);

      if (mode === 'split') {
        recomputeBlocks();
        syncPreviewToEditor();
      }
    }

    btnModeEditor.addEventListener('click', () => togglePane('editor'));
    btnModePreview.addEventListener('click', () => togglePane('preview'));
    updateViewModeUI();

    // --- Draggable Workspace Splitter ---
    const workspaceSplitter = document.getElementById('workspace-splitter');
    const editorPane = document.getElementById('editor-pane');
    let isSplitterDragging = false;

    function applySplitRatio(ratioPercent) {
      const clamped = Math.max(15, Math.min(85, ratioPercent));
      editorPane.style.width = clamped.toFixed(2) + '%';
      editorPane.style.flex = 'none';
      preview.style.flex = '1 1 0';
      try {
        localStorage.setItem('md_converter_split_ratio', clamped.toFixed(2));
      } catch (_) {}
    }

    try {
      const savedRatio = localStorage.getItem('md_converter_split_ratio');
      if (savedRatio) {
        const val = parseFloat(savedRatio);
        if (!isNaN(val) && val >= 15 && val <= 85) {
          applySplitRatio(val);
        }
      }
    } catch (_) {}

    if (workspaceSplitter) {
      workspaceSplitter.addEventListener('pointerdown', (e) => {
        if (e.button !== 0) return;
        if (workspace.classList.contains('mode-editor-only') || workspace.classList.contains('mode-preview-only')) return;

        isSplitterDragging = true;
        try { workspaceSplitter.setPointerCapture(e.pointerId); } catch (_) {}
        workspaceSplitter.classList.add('dragging');
        document.body.style.cursor = 'col-resize';
        document.body.style.userSelect = 'none';
        textarea.style.pointerEvents = 'none';
        preview.style.pointerEvents = 'none';

        const onPointerMove = (moveEvent) => {
          if (!isSplitterDragging) return;
          const rect = workspace.getBoundingClientRect();
          if (rect.width <= 0) return;

          const minPx = Math.min(180, rect.width * 0.2);
          // In RTL row-reverse, editor pane is anchored to the right edge
          let editorWidthPx = isRTL ? (rect.right - moveEvent.clientX) : (moveEvent.clientX - rect.left);
          editorWidthPx = Math.max(minPx, Math.min(rect.width - minPx, editorWidthPx));

          const percent = (editorWidthPx / rect.width) * 100;
          applySplitRatio(percent);
        };

        const onPointerUp = () => {
          if (!isSplitterDragging) return;
          isSplitterDragging = false;
          try { workspaceSplitter.releasePointerCapture(e.pointerId); } catch (_) {}
          workspaceSplitter.classList.remove('dragging');
          document.body.style.cursor = '';
          document.body.style.userSelect = '';
          textarea.style.pointerEvents = '';
          preview.style.pointerEvents = '';

          window.removeEventListener('pointermove', onPointerMove);
          window.removeEventListener('pointerup', onPointerUp);
          window.removeEventListener('pointercancel', onPointerUp);

          recomputeBlocks();
          syncPreviewToEditor();
        };

        window.addEventListener('pointermove', onPointerMove);
        window.addEventListener('pointerup', onPointerUp);
        window.addEventListener('pointercancel', onPointerUp);
      });

      workspaceSplitter.addEventListener('dblclick', () => {
        applySplitRatio(50);
        recomputeBlocks();
        syncPreviewToEditor();
      });
    }

    // --- Font Size & Zoom Controls ---
    let currentZoom = 1.0;
    const ZOOM_MIN = 0.6;
    const ZOOM_MAX = 2.5;
    const ZOOM_STEP = 0.08;

    function setZoom(val) {
      currentZoom = Math.min(ZOOM_MAX, Math.max(ZOOM_MIN, Math.round(val * 100) / 100));
      const edSize = (14.5 * currentZoom).toFixed(1);
      const prSize = (14 * currentZoom).toFixed(1);
      document.documentElement.style.setProperty('--editor-font-size', edSize + 'px');
      document.documentElement.style.setProperty('--preview-font-size', prSize + 'px');
      const lbl = document.getElementById('lbl-font-zoom');
      if (lbl) lbl.textContent = Math.round(currentZoom * 100) + '%';
      try {
        localStorage.setItem('md_converter_font_zoom', currentZoom.toFixed(2));
      } catch (e) {}
      setTimeout(() => {
        recomputeBlocks();
        syncPreviewToEditor();
      }, 30);
    }

    function zoomIn() {
      setZoom(currentZoom + ZOOM_STEP);
    }

    function zoomOut() {
      setZoom(currentZoom - ZOOM_STEP);
    }

    function resetZoom() {
      setZoom(1.0);
    }

    const btnFontDec = document.getElementById('btn-font-dec');
    const btnFontInc = document.getElementById('btn-font-inc');
    const btnFontReset = document.getElementById('btn-font-reset');

    if (btnFontDec) btnFontDec.addEventListener('click', zoomOut);
    if (btnFontInc) btnFontInc.addEventListener('click', zoomIn);
    if (btnFontReset) btnFontReset.addEventListener('click', resetZoom);

    // Ctrl + Mouse Wheel Zoom
    window.addEventListener('wheel', (e) => {
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault();
        if (e.deltaY < 0) {
          zoomIn();
        } else if (e.deltaY > 0) {
          zoomOut();
        }
      }
    }, { passive: false });

    // Restore saved zoom level
    try {
      const savedZoom = parseFloat(localStorage.getItem('md_converter_font_zoom'));
      if (!isNaN(savedZoom) && savedZoom >= ZOOM_MIN && savedZoom <= ZOOM_MAX) {
        setZoom(savedZoom);
      }
    } catch (e) {}

    // --- Smart Block-Aware Continuous Two-Way Synchronized Scrolling ---
    const mirror = document.createElement('div');
    mirror.id = 'editor-scroll-mirror';
    mirror.setAttribute('aria-hidden', 'true');
    Object.assign(mirror.style, {
      position: 'absolute',
      top: '-99999px',
      left: '-99999px',
      visibility: 'hidden',
      pointerEvents: 'none',
      overflow: 'hidden',
      boxSizing: 'border-box'
    });
    document.body.appendChild(mirror);

    function syncMirrorStyle() {
      const cs = window.getComputedStyle(textarea);
      mirror.style.width = textarea.clientWidth + 'px';
      mirror.style.paddingTop = cs.paddingTop;
      mirror.style.paddingBottom = cs.paddingBottom;
      mirror.style.paddingLeft = cs.paddingLeft;
      mirror.style.paddingRight = cs.paddingRight;
      mirror.style.fontFamily = cs.fontFamily;
      mirror.style.fontSize = cs.fontSize;
      mirror.style.lineHeight = cs.lineHeight;
      mirror.style.fontWeight = cs.fontWeight;
      mirror.style.letterSpacing = cs.letterSpacing;
      mirror.style.wordSpacing = cs.wordSpacing;
      mirror.style.direction = cs.direction;
      mirror.style.unicodeBidi = cs.unicodeBidi;
      mirror.style.textAlign = cs.textAlign;
      mirror.style.whiteSpace = 'pre-wrap';
      mirror.style.wordBreak = 'break-word';
      mirror.style.overflowWrap = 'break-word';
      mirror.style.tabSize = cs.tabSize;
    }

    let editorBlocks = [];
    let previewBlocks = [];
    let blockTokensData = [];

    function updateMirrorContent(blockList) {
      if (!mirror) return;
      mirror.innerHTML = blockList.map(b => `<span id="m-blk-${b.id}">${escapeHtml(b.raw)}</span>`).join('');
    }

    function recomputeBlocks() {
      if (workspace.classList.contains('mode-editor-only') || workspace.classList.contains('mode-preview-only')) {
        return;
      }
      if (!blockTokensData.length) {
        editorBlocks = [];
        previewBlocks = [];
        return;
      }

      syncMirrorStyle();
      const mirrorRect = mirror.getBoundingClientRect();
      const eBlocks = [];
      for (let i = 0; i < blockTokensData.length; i++) {
        const span = document.getElementById(`m-blk-${i}`);
        if (span) {
          const rects = span.getClientRects();
          if (rects.length > 0) {
            const top = rects[0].top - mirrorRect.top;
            const bottom = rects[rects.length - 1].bottom - mirrorRect.top;
            eBlocks.push({ id: i, top, bottom });
          } else {
            const prevBottom = eBlocks.length > 0 ? eBlocks[eBlocks.length - 1].bottom : 0;
            eBlocks.push({ id: i, top: prevBottom, bottom: prevBottom });
          }
        }
      }

      if (eBlocks.length > 0) {
        eBlocks[0].top = 0;
        for (let i = 0; i < eBlocks.length - 1; i++) {
          const mid = (eBlocks[i].bottom + eBlocks[i + 1].top) / 2;
          eBlocks[i].bottom = mid;
          eBlocks[i + 1].top = mid;
        }
        eBlocks[eBlocks.length - 1].bottom = textarea.scrollHeight;
      }
      editorBlocks = eBlocks;

      const previewRect = preview.getBoundingClientRect();
      const pScroll = preview.scrollTop;
      const pBlocks = [];
      for (let i = 0; i < blockTokensData.length; i++) {
        const el = preview.querySelector(`[data-block="${i}"]`);
        if (el) {
          const r = el.getBoundingClientRect();
          const top = r.top - previewRect.top + pScroll;
          const bottom = r.bottom - previewRect.top + pScroll;
          pBlocks.push({ id: i, top, bottom });
        } else {
          const prevBottom = pBlocks.length > 0 ? pBlocks[pBlocks.length - 1].bottom : 0;
          pBlocks.push({ id: i, top: prevBottom, bottom: prevBottom });
        }
      }

      if (pBlocks.length > 0) {
        pBlocks[0].top = 0;
        for (let i = 0; i < pBlocks.length - 1; i++) {
          const mid = (pBlocks[i].bottom + pBlocks[i + 1].top) / 2;
          pBlocks[i].bottom = mid;
          pBlocks[i + 1].top = mid;
        }
        pBlocks[pBlocks.length - 1].bottom = preview.scrollHeight;
      }
      previewBlocks = pBlocks;
    }

    function editorToPreview(editorScrollTop) {
      const editorMax = textarea.scrollHeight - textarea.clientHeight;
      const previewMax = preview.scrollHeight - preview.clientHeight;
      if (editorMax <= 0 || previewMax <= 0 || !editorBlocks.length || !previewBlocks.length) {
        return (editorMax > 0 && previewMax > 0) ? (editorScrollTop / editorMax) * previewMax : 0;
      }
      if (editorScrollTop <= 0) return 0;
      if (editorScrollTop >= editorMax) return previewMax;

      const viewRatio = editorScrollTop / editorMax;
      const Y = editorScrollTop + viewRatio * textarea.clientHeight;

      let blockIndex = 0;
      for (let i = 0; i < editorBlocks.length; i++) {
        if (Y >= editorBlocks[i].top && Y <= editorBlocks[i].bottom) {
          blockIndex = i;
          break;
        } else if (Y < editorBlocks[i].top) {
          blockIndex = Math.max(0, i - 1);
          break;
        } else if (i === editorBlocks.length - 1) {
          blockIndex = i;
        }
      }

      const eb = editorBlocks[blockIndex];
      const pb = previewBlocks[blockIndex] || previewBlocks[previewBlocks.length - 1];
      const eSpan = Math.max(1, eb.bottom - eb.top);
      const alpha = Math.min(1, Math.max(0, (Y - eb.top) / eSpan));
      const pSpan = Math.max(1, pb.bottom - pb.top);
      const targetYPreview = pb.top + alpha * pSpan;

      const targetPreviewScroll = targetYPreview * (previewMax / preview.scrollHeight);
      return Math.min(previewMax, Math.max(0, targetPreviewScroll));
    }

    function previewToEditor(previewScrollTop) {
      const editorMax = textarea.scrollHeight - textarea.clientHeight;
      const previewMax = preview.scrollHeight - preview.clientHeight;
      if (editorMax <= 0 || previewMax <= 0 || !editorBlocks.length || !previewBlocks.length) {
        return (editorMax > 0 && previewMax > 0) ? (previewScrollTop / previewMax) * editorMax : 0;
      }
      if (previewScrollTop <= 0) return 0;
      if (previewScrollTop >= previewMax) return editorMax;

      const viewRatio = previewScrollTop / previewMax;
      const Y_p = previewScrollTop + viewRatio * preview.clientHeight;

      let blockIndex = 0;
      for (let i = 0; i < previewBlocks.length; i++) {
        if (Y_p >= previewBlocks[i].top && Y_p <= previewBlocks[i].bottom) {
          blockIndex = i;
          break;
        } else if (Y_p < previewBlocks[i].top) {
          blockIndex = Math.max(0, i - 1);
          break;
        } else if (i === previewBlocks.length - 1) {
          blockIndex = i;
        }
      }

      const pb = previewBlocks[blockIndex];
      const eb = editorBlocks[blockIndex] || editorBlocks[editorBlocks.length - 1];
      const pSpan = Math.max(1, pb.bottom - pb.top);
      const alpha = Math.min(1, Math.max(0, (Y_p - pb.top) / pSpan));
      const eSpan = Math.max(1, eb.bottom - eb.top);
      const targetYEditor = eb.top + alpha * eSpan;

      const targetEditorScroll = targetYEditor * (editorMax / textarea.scrollHeight);
      return Math.min(editorMax, Math.max(0, targetEditorScroll));
    }

    let activeScrollSource = null;
    let scrollReleaseTimer = null;

    function syncPreviewToEditor() {
      if (workspace.classList.contains('mode-editor-only') || workspace.classList.contains('mode-preview-only')) return;
      const target = editorToPreview(textarea.scrollTop);
      preview.scrollTop = target;
    }

    function syncEditorFromPreview() {
      if (workspace.classList.contains('mode-editor-only') || workspace.classList.contains('mode-preview-only')) return;
      const target = previewToEditor(preview.scrollTop);
      textarea.scrollTop = target;
    }

    function handleEditorScroll() {
      if (activeScrollSource === 'preview') return;
      activeScrollSource = 'editor';
      clearTimeout(scrollReleaseTimer);

      syncPreviewToEditor();

      scrollReleaseTimer = setTimeout(() => {
        activeScrollSource = null;
      }, 100);
    }

    function handlePreviewScroll() {
      if (activeScrollSource === 'editor') return;
      activeScrollSource = 'preview';
      clearTimeout(scrollReleaseTimer);

      syncEditorFromPreview();

      scrollReleaseTimer = setTimeout(() => {
        activeScrollSource = null;
      }, 100);
    }

    textarea.addEventListener('scroll', handleEditorScroll, { passive: true });
    preview.addEventListener('scroll', handlePreviewScroll, { passive: true });

    textarea.addEventListener('mouseenter', () => { activeScrollSource = 'editor'; });
    textarea.addEventListener('pointerdown', () => { activeScrollSource = 'editor'; });
    textarea.addEventListener('wheel', () => { activeScrollSource = 'editor'; }, { passive: true });
    textarea.addEventListener('keydown', () => { activeScrollSource = 'editor'; });

    preview.addEventListener('mouseenter', () => { activeScrollSource = 'preview'; });
    preview.addEventListener('pointerdown', () => { activeScrollSource = 'preview'; });
    preview.addEventListener('wheel', () => { activeScrollSource = 'preview'; }, { passive: true });

    // Catch image load events to update preview measurements dynamically
    preview.addEventListener('load', (e) => {
      if (e.target && e.target.tagName === 'IMG') {
        recomputeBlocks();
        if (activeScrollSource === 'editor' || !activeScrollSource) {
          syncPreviewToEditor();
        }
      }
    }, true);

    window.addEventListener('resize', () => {
      recomputeBlocks();
    });

    if (window.ResizeObserver) {
      const ro = new ResizeObserver(() => {
        recomputeBlocks();
      });
      ro.observe(textarea);
      ro.observe(preview);
    }

    // Mermaid Diagram Action Buttons (Copy Image to Clipboard & Save as PNG)
    preview.addEventListener('click', async (e) => {
      const copyBtn = e.target.closest('.btn-copy-mermaid');
      const saveBtn = e.target.closest('.btn-save-mermaid');
      if (!copyBtn && !saveBtn) return;

      e.preventDefault();
      e.stopPropagation();

      const btn = copyBtn || saveBtn;
      const wrap = btn.closest('.mermaid-wrap');
      if (!wrap) return;

      const rawEncoded = wrap.getAttribute('data-mermaid-raw');
      if (!rawEncoded) return;
      const code = decodeURIComponent(rawEncoded);
      const fontSize = (typeof convertConfig !== 'undefined' && convertConfig.mermaid_font_size) ? convertConfig.mermaid_font_size : 18;
      const isBT = (typeof convertConfig !== 'undefined' && convertConfig.mermaid_bt);
      const api = window.pywebview && window.pywebview.api;
      if (!api) {
        showToast("Backend connection is initializing...", false);
        return;
      }

      if (copyBtn) {
        const origHtml = copyBtn.innerHTML;
        copyBtn.innerHTML = '<span class="btn-icon">⏳</span> <span class="btn-text">Copying...</span>';
        copyBtn.disabled = true;
        try {
          const res = await api.copy_mermaid_image(code, fontSize, isBT);
          if (res && res.success) {
            copyBtn.innerHTML = '<span class="btn-icon">✓</span> <span class="btn-text">Copied!</span>';
            showToast("📋 Diagram image copied! Ready to paste (Ctrl+V) in Telegram/WhatsApp", true);
            setTimeout(() => {
              if (copyBtn.isConnected) {
                copyBtn.innerHTML = origHtml;
                copyBtn.disabled = false;
              }
            }, 2200);
          } else {
            showToast("Copy failed: " + ((res && res.error) || "Error"), false);
            copyBtn.innerHTML = origHtml;
            copyBtn.disabled = false;
          }
        } catch (err) {
          showToast("Error copying image: " + err, false);
          copyBtn.innerHTML = origHtml;
          copyBtn.disabled = false;
        }
      } else if (saveBtn) {
        const origHtml = saveBtn.innerHTML;
        saveBtn.innerHTML = '<span class="btn-icon">⏳</span> <span class="btn-text">Saving...</span>';
        saveBtn.disabled = true;
        try {
          const res = await api.save_mermaid_image(code, fontSize, isBT);
          if (res && res.success) {
            saveBtn.innerHTML = '<span class="btn-icon">✓</span> <span class="btn-text">Saved!</span>';
            showToast("💾 Saved image: " + (res.filename || ""), true);
            setTimeout(() => {
              if (saveBtn.isConnected) {
                saveBtn.innerHTML = origHtml;
                saveBtn.disabled = false;
              }
            }, 2200);
          } else if (res && res.cancelled) {
            saveBtn.innerHTML = origHtml;
            saveBtn.disabled = false;
          } else {
            showToast("Save failed: " + ((res && res.error) || "Error"), false);
            saveBtn.innerHTML = origHtml;
            saveBtn.disabled = false;
          }
        } catch (err) {
          showToast("Error saving image: " + err, false);
          saveBtn.innerHTML = origHtml;
          saveBtn.disabled = false;
        }
      }
    });

    // Double-Click In-Place Preview Block Editing
    preview.addEventListener('dblclick', (e) => {
      if (e.target.closest('button, a, .mermaid-actions, .col-resizer, .inline-block-editor-wrap')) {
        return;
      }
      const blockEl = e.target.closest('[data-block]');
      if (!blockEl) return;
      e.preventDefault();
      e.stopPropagation();
      openInlineBlockEditor(blockEl, e);
    });

    // Theme Toggle
    document.getElementById('btn-theme-toggle').addEventListener('click', () => {
      const cur = document.body.getAttribute('data-theme');
      const next = cur === 'dark' ? 'light' : 'dark';
      document.body.setAttribute('data-theme', next);
      initMermaid(next);
      updatePreview();
    });

    // Save File logic
    async function saveDocument(force = false) {
      if (activeInlineEditor) {
        commitActiveInlineEditor();
      }
      const api = window.pywebview && window.pywebview.api;
      if (!api) {
        showToast("Backend connection is initializing...", false);
        return false;
      }
      try {
        const res = await api.save_file(textarea.value, force === true);
        if (res && res.success) {
          setSavedStatus(true, true);
          showToast(res.message || "File saved successfully");
          return true;
        }
        if (res && res.conflict && !force) {
          const overwrite = window.confirm(
            "This file was modified on disk since you opened it.\n\n" +
            "Overwrite the external changes with the content in this window?"
          );
          if (overwrite) {
            return saveDocument(true);
          }
          showToast("Save cancelled — reload the file to see the external changes.", false);
          return false;
        }
        showToast((res && res.error) || "Error saving file", false);
        return false;
      } catch (err) {
        showToast("Error saving file: " + err, false);
        return false;
      }
    }
    if (btnSave) {
      btnSave.addEventListener('click', () => saveDocument(false));
    }

    // Reload File from Disk & Auto-Sync
    let isReloading = false;
    let isCheckingDisk = false;

    async function reloadFromDisk(force = false) {
      if (isReloading) return;
      const api = window.pywebview && window.pywebview.api;
      if (!api || typeof api.reload_file !== 'function') {
        showToast("Backend connection is initializing...", false);
        return;
      }

      if (isDirty && !force) {
        const confirmDiscard = window.confirm(
          "You have unsaved edits in this window.\n\n" +
          "Discard your unsaved changes and reload the latest version from disk?"
        );
        if (!confirmDiscard) return;
      }

      try {
        isReloading = true;
        const res = await api.reload_file();
        if (res && res.success && res.content !== undefined) {
          const scrollPos = textarea.scrollTop;
          textarea.value = res.content;
          setSavedStatus(true, true);
          updatePreview();
          pushHistory();
          textarea.scrollTop = scrollPos;
          showToast("📄 Reloaded from disk", true);
        } else if (res && res.error) {
          showToast(res.error, false);
        }
      } catch (err) {
        showToast("Error reloading file: " + err, false);
      } finally {
        isReloading = false;
      }
    }

    async function checkDiskModification() {
      if (isCheckingDisk || isReloading || activeInlineEditor) return;
      const api = window.pywebview && window.pywebview.api;
      if (!api || typeof api.check_file_modified !== 'function') return;

      try {
        isCheckingDisk = true;
        const res = await api.check_file_modified();
        if (res && res.success && res.is_modified) {
          if (!isDirty) {
            await reloadFromDisk(true);
          } else {
            showToast("⚠️ File was modified on disk (Click 'Reload' to update)", false);
            if (btnReload) {
              btnReload.classList.add('btn-pulse');
              setTimeout(() => btnReload.classList.remove('btn-pulse'), 3500);
            }
          }
        }
      } catch (err) {
        // Silently ignore background polling exceptions
      } finally {
        isCheckingDisk = false;
      }
    }

    if (btnReload) {
      btnReload.addEventListener('click', () => reloadFromDisk(false));
    }

    window.addEventListener('focus', () => {
      checkDiskModification();
    });

    setInterval(() => {
      if (document.visibilityState === 'visible') {
        checkDiskModification();
      }
    }, 2500);

    // Safe local storage helpers (WebView2 opaque origin may restrict localStorage)
    function storageGet(key, fallback) {
      try {
        if (typeof window !== 'undefined' && window.localStorage) {
          const v = window.localStorage.getItem(key);
          return v !== null ? v : fallback;
        }
      } catch (e) {}
      return fallback;
    }

    function storageSet(key, value) {
      try {
        if (typeof window !== 'undefined' && window.localStorage) {
          window.localStorage.setItem(key, value);
        }
      } catch (e) {}
    }

    // Conversion Settings State & Persistence
    const convertConfig = {
      engine: storageGet('md_conv_engine', 'graphic'),
      target: storageGet('md_conv_target', 'mobile'),
      pdf: storageGet('md_conv_pdf', 'true') !== 'false',
      docx: storageGet('md_conv_docx', 'true') !== 'false',
      mermaid_bt: storageGet('md_mermaid_bt', 'false') === 'true',
      mermaid_font_size: parseInt(storageGet('md_mermaid_font_size', '18'), 10) || 18
    };

    const convertWidget = document.getElementById('convert-widget');
    const convertPopover = document.getElementById('convert-popover');
    const btnMainConvert = document.getElementById('btn-convert');
    const btnClosePopover = document.getElementById('btn-close-popover');
    const btnPopoverConvert = document.getElementById('btn-popover-convert');
    const chkPdf = document.getElementById('chk-export-pdf');
    const chkDocx = document.getElementById('chk-export-docx');
    const chkMermaidBt = document.getElementById('chk-mermaid-bt');
    const numMermaidFontSize = document.getElementById('num-mermaid-font-size');

    function syncConvertUI() {
      try {
        const curEng = (convertConfig.engine === 'word' || convertConfig.engine === 'classic') ? 'classic' : 'graphic';
        document.querySelectorAll('#group-engine .option-pill').forEach(pill => {
          pill.classList.toggle('active', pill.getAttribute('data-engine') === curEng);
        });
        document.querySelectorAll('#group-target .option-pill').forEach(pill => {
          pill.classList.toggle('active', pill.getAttribute('data-target') === convertConfig.target);
        });
        if (chkPdf) chkPdf.checked = convertConfig.pdf;
        if (chkDocx) chkDocx.checked = convertConfig.docx;
        if (chkMermaidBt) chkMermaidBt.checked = convertConfig.mermaid_bt;
        if (numMermaidFontSize) numMermaidFontSize.value = convertConfig.mermaid_font_size;

        const formats = [];
        if (convertConfig.pdf) formats.push('PDF');
        if (convertConfig.docx) formats.push('Word');
        const formatStr = formats.length ? formats.join(' & ') : 'None';
        const engStr = curEng === 'graphic' ? 'Modern Graphic' : 'Formal Classic';
        const targetStr = convertConfig.target === 'mobile' ? 'Mobile' : 'A4';
        const btnConv = document.getElementById('btn-convert');
        if (btnConv) btnConv.title = `Convert to ${formatStr} (${engStr}, ${targetStr})`;
      } catch (e) {}
    }

    document.querySelectorAll('#group-engine .option-pill').forEach(pill => {
      pill.addEventListener('click', () => {
        convertConfig.engine = pill.getAttribute('data-engine');
        storageSet('md_conv_engine', convertConfig.engine);
        syncConvertUI();
      });
    });

    document.querySelectorAll('#group-target .option-pill').forEach(pill => {
      pill.addEventListener('click', () => {
        convertConfig.target = pill.getAttribute('data-target');
        storageSet('md_conv_target', convertConfig.target);
        syncConvertUI();
      });
    });

    if (chkPdf) {
      chkPdf.addEventListener('change', () => {
        convertConfig.pdf = chkPdf.checked;
        storageSet('md_conv_pdf', convertConfig.pdf);
        syncConvertUI();
      });
    }

    if (chkDocx) {
      chkDocx.addEventListener('change', () => {
        convertConfig.docx = chkDocx.checked;
        storageSet('md_conv_docx', convertConfig.docx);
        syncConvertUI();
      });
    }

    if (chkMermaidBt) {
      chkMermaidBt.addEventListener('change', () => {
        convertConfig.mermaid_bt = chkMermaidBt.checked;
        storageSet('md_mermaid_bt', convertConfig.mermaid_bt ? 'true' : 'false');
        updatePreview();
      });
    }

    if (numMermaidFontSize) {
      numMermaidFontSize.value = convertConfig.mermaid_font_size;
      const applyFontSize = () => {
        let val = parseInt(numMermaidFontSize.value, 10);
        if (isNaN(val) || val < 8) val = 8;
        if (val > 48) val = 48;
        convertConfig.mermaid_font_size = val;
        numMermaidFontSize.value = val;
        storageSet('md_mermaid_font_size', String(val));
        initMermaid(undefined, val);
        updatePreview();
      };
      numMermaidFontSize.addEventListener('change', applyFontSize);
      numMermaidFontSize.addEventListener('input', () => {
        const val = parseInt(numMermaidFontSize.value, 10);
        if (!isNaN(val) && val >= 8 && val <= 48) {
          convertConfig.mermaid_font_size = val;
          storageSet('md_mermaid_font_size', String(val));
          initMermaid(undefined, val);
          clearTimeout(debounceTimer);
          debounceTimer = setTimeout(updatePreview, 120);
        }
      });
    }

    if (btnMainConvert && convertPopover) {
      btnMainConvert.addEventListener('click', (e) => {
        e.stopPropagation();
        convertPopover.classList.toggle('show');
      });
    }

    if (btnClosePopover && convertPopover) {
      btnClosePopover.addEventListener('click', () => {
        convertPopover.classList.remove('show');
      });
    }

    document.addEventListener('click', (e) => {
      if (convertWidget && !convertWidget.contains(e.target) && convertPopover) {
        convertPopover.classList.remove('show');
      }
    });

    async function executeConversion() {
      if (activeInlineEditor) {
        commitActiveInlineEditor();
      }
      if (!convertConfig.pdf && !convertConfig.docx) {
        showToast("Please select at least one format (PDF or Word) in settings", false);
        return;
      }
      if (convertPopover) convertPopover.classList.remove('show');
      if (isDirty) {
        const saved = await saveDocument(false);
        if (!saved) return;
      }
      const api = window.pywebview && window.pywebview.api;
      if (api) {
        showToast("Starting conversion engine...", true);
        const res = await api.convert_file({
          engine: convertConfig.engine,
          target: convertConfig.target,
          export_docx: convertConfig.docx,
          export_pdf: convertConfig.pdf,
          mermaid_bt: convertConfig.mermaid_bt,
          mermaid_font_size: convertConfig.mermaid_font_size
        });
        if (res && res.success) {
          showToast(res.message || "Document converted successfully!", true);
        } else {
          showToast((res && res.error) || "Conversion failed", false);
        }
      }
    }

    if (btnPopoverConvert) btnPopoverConvert.addEventListener('click', executeConversion);

    syncConvertUI();

    // Reveal in Explorer
    const btnOpenFolder = document.getElementById('btn-open-folder');
    if (btnOpenFolder) {
      btnOpenFolder.addEventListener('click', () => {
        const api = window.pywebview && window.pywebview.api;
        if (api) {
          api.reveal_in_folder();
        }
      });
    }

    function clearPreviewHighlights() {
      try {
        const marks = preview.querySelectorAll('mark.search-highlight');
        marks.forEach(m => {
          const parent = m.parentNode;
          if (parent) {
            parent.replaceChild(document.createTextNode(m.textContent), m);
            parent.normalize();
          }
        });
      } catch (e) {}
    }

    function highlightPreview(query, activeIdx) {
      clearPreviewHighlights();
      if (!query || !query.trim()) return;
      try {
        const queryLower = query.toLowerCase();
        const walker = document.createTreeWalker(preview, NodeFilter.SHOW_TEXT, {
          acceptNode(node) {
            const p = node.parentElement;
            if (p && p.closest('.katex, .mermaid, .mermaid-actions, .inline-block-editor-wrap')) {
              return NodeFilter.FILTER_REJECT;
            }
            return NodeFilter.FILTER_ACCEPT;
          }
        }, false);
        const textNodes = [];
        while (walker.nextNode()) {
          textNodes.push(walker.currentNode);
        }
        let matchCounter = 0;
        for (const node of textNodes) {
          let currentNode = node;
          while (currentNode) {
            const val = currentNode.nodeValue;
            if (!val) break;
            const idx = val.toLowerCase().indexOf(queryLower);
            if (idx === -1) break;
            const span = document.createElement('mark');
            span.className = 'search-highlight';
            if (matchCounter === activeIdx) {
              span.classList.add('active-match');
            }
            matchCounter++;
            const matchedNode = currentNode.splitText(idx);
            const remainingNode = matchedNode.splitText(query.length);
            span.textContent = matchedNode.nodeValue;
            matchedNode.parentNode.replaceChild(span, matchedNode);
            currentNode = remainingNode;
          }
        }
        const activeMark = preview.querySelector('mark.search-highlight.active-match');
        if (activeMark) {
          activeMark.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }
      } catch (e) {}
    }

    function goToMatch(index) {
      if (!searchMatches.length || index < 0 || index >= searchMatches.length) return;
      currentMatchIndex = index;
      searchCount.textContent = `${currentMatchIndex + 1}/${searchMatches.length}`;
      searchCount.classList.remove('no-matches');
      btnSearchPrev.disabled = false;
      btnSearchNext.disabled = false;

      const match = searchMatches[currentMatchIndex];
      textarea.setSelectionRange(match.start, match.end);

      const linesBefore = textarea.value.substring(0, match.start).split('\n');
      const lineIndex = linesBefore.length - 1;
      const lineHeight = 25;
      const targetScroll = Math.max(0, (lineIndex * lineHeight) - Math.floor(textarea.clientHeight / 2) + 16);
      textarea.scrollTop = targetScroll;

      highlightPreview(searchInput.value, currentMatchIndex);
    }

    function navigateSearch(direction) {
      if (!searchMatches.length) {
        if (searchInput.value.trim()) performSearch(true);
        return;
      }
      let nextIndex = currentMatchIndex + direction;
      if (nextIndex >= searchMatches.length) nextIndex = 0;
      if (nextIndex < 0) nextIndex = searchMatches.length - 1;
      goToMatch(nextIndex);
    }

    function performSearch(jumpToFirst = true) {
      const query = searchInput.value;
      btnSearchClear.style.display = query ? 'inline-flex' : 'none';

      if (!query) {
        searchMatches = [];
        currentMatchIndex = -1;
        searchCount.textContent = '';
        searchCount.classList.remove('no-matches');
        btnSearchPrev.disabled = true;
        btnSearchNext.disabled = true;
        clearPreviewHighlights();
        return;
      }

      const text = textarea.value;
      const textLower = text.toLowerCase();
      const queryLower = query.toLowerCase();
      const matches = [];
      let pos = 0;

      while (pos < textLower.length) {
        const idx = textLower.indexOf(queryLower, pos);
        if (idx === -1) break;
        matches.push({ start: idx, end: idx + query.length });
        pos = idx + Math.max(1, query.length);
      }

      searchMatches = matches;

      if (matches.length === 0) {
        currentMatchIndex = -1;
        searchCount.textContent = '0/0';
        searchCount.classList.add('no-matches');
        btnSearchPrev.disabled = true;
        btnSearchNext.disabled = true;
        clearPreviewHighlights();
      } else {
        searchCount.classList.remove('no-matches');
        btnSearchPrev.disabled = false;
        btnSearchNext.disabled = false;

        let targetIdx = 0;
        if (!jumpToFirst && currentMatchIndex >= 0 && currentMatchIndex < matches.length) {
          targetIdx = currentMatchIndex;
        } else {
          const curStart = textarea.selectionStart;
          const nearest = matches.findIndex(m => m.start >= curStart);
          targetIdx = nearest !== -1 ? nearest : 0;
        }
        goToMatch(targetIdx);
      }
    }

    function openSearchBox() {
      if (workspace.classList.contains('mode-preview-only')) {
        setViewMode('split');
      }
      const selStart = textarea.selectionStart;
      const selEnd = textarea.selectionEnd;
      if (selEnd > selStart) {
        const selected = textarea.value.substring(selStart, selEnd).trim();
        if (selected && !selected.includes('\n') && selected.length <= 100) {
          searchInput.value = selected;
        }
      }
      searchInput.focus();
      searchInput.select();
      performSearch(false);
    }

    if (searchInput) {
      searchInput.addEventListener('input', () => {
        clearTimeout(searchDebounceTimer);
        searchDebounceTimer = setTimeout(() => performSearch(true), 120);
      });

      searchInput.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') {
          e.preventDefault();
          textarea.focus();
        } else if (e.key === 'Enter') {
          e.preventDefault();
          navigateSearch(e.shiftKey ? -1 : 1);
        }
      });
    }

    if (btnSearchPrev) btnSearchPrev.addEventListener('click', () => navigateSearch(-1));
    if (btnSearchNext) btnSearchNext.addEventListener('click', () => navigateSearch(1));
    if (btnSearchClear) {
      btnSearchClear.addEventListener('click', () => {
        searchInput.value = '';
        performSearch(false);
        searchInput.focus();
      });
    }

    // --- Find & Replace ---
    function toggleReplace(forceShow) {
      if (!replaceBoxWrapper) return false;
      const isVisible = replaceBoxWrapper.style.display !== 'none';
      const show = (forceShow !== undefined) ? forceShow : !isVisible;
      if (show) {
        if (workspace.classList.contains('mode-preview-only')) {
          setViewMode('split');
        }
        replaceBoxWrapper.style.display = 'flex';
      } else {
        replaceBoxWrapper.style.display = 'none';
      }
      if (btnToggleReplace) {
        btnToggleReplace.classList.toggle('active', show);
      }
      return show;
    }

    function openReplaceBox() {
      toggleReplace(true);
      const selStart = textarea.selectionStart;
      const selEnd = textarea.selectionEnd;
      if (selEnd > selStart) {
        const selected = textarea.value.substring(selStart, selEnd).trim();
        if (selected && !selected.includes('\n') && selected.length <= 100) {
          searchInput.value = selected;
          performSearch(false);
          if (editorReplaceInput) {
            editorReplaceInput.focus();
            editorReplaceInput.select();
          }
          return;
        }
      }
      if (!searchInput.value) {
        searchInput.focus();
        searchInput.select();
      } else if (editorReplaceInput) {
        editorReplaceInput.focus();
        editorReplaceInput.select();
      }
    }

    function replaceOne() {
      const query = searchInput.value;
      if (!query) return;

      if (!searchMatches.length) {
        performSearch(true);
        if (!searchMatches.length) return;
      }

      if (currentMatchIndex < 0 || currentMatchIndex >= searchMatches.length) {
        goToMatch(0);
      }

      const match = searchMatches[currentMatchIndex];
      if (!match) return;

      const replaceVal = editorReplaceInput ? editorReplaceInput.value : '';
      const val = textarea.value;

      textarea.value = val.substring(0, match.start) + replaceVal + val.substring(match.end);
      setSavedStatus(false);
      updatePreview();
      pushHistory();

      performSearch(false);
      if (searchMatches.length > 0) {
        const nextPos = match.start + replaceVal.length;
        const nextMatchIdx = searchMatches.findIndex(m => m.start >= nextPos);
        goToMatch(nextMatchIdx !== -1 ? nextMatchIdx : 0);
      }
    }

    function replaceAll() {
      const query = searchInput.value;
      if (!query) return;

      const text = textarea.value;
      const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const regex = new RegExp(escaped, 'gi');
      const matchCount = (text.match(regex) || []).length;
      if (matchCount === 0) {
        showToast("No matches found", false);
        return;
      }

      const replaceVal = editorReplaceInput ? editorReplaceInput.value : '';
      textarea.value = text.replace(regex, () => replaceVal);
      setSavedStatus(false);
      updatePreview();
      pushHistory();
      performSearch(false);
      showToast(`Replaced ${matchCount.toLocaleString('en-US')} occurrence${matchCount > 1 ? 's' : ''}`, true);
    }

    if (btnToggleReplace) {
      btnToggleReplace.addEventListener('click', () => {
        const isVisible = replaceBoxWrapper && replaceBoxWrapper.style.display !== 'none';
        if (isVisible) {
          toggleReplace(false);
          searchInput.focus();
        } else {
          openReplaceBox();
        }
      });
    }

    if (btnReplaceOne) btnReplaceOne.addEventListener('click', replaceOne);
    if (btnReplaceAll) btnReplaceAll.addEventListener('click', replaceAll);

    if (editorReplaceInput) {
      editorReplaceInput.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') {
          e.preventDefault();
          textarea.focus();
        } else if (e.key === 'Enter') {
          e.preventDefault();
          if (e.ctrlKey || e.altKey) {
            replaceAll();
          } else {
            replaceOne();
          }
        }
      });
    }

    // Re-resolve local images once the native bridge is available.
    window.addEventListener('pywebviewready', () => {
      resolvePreviewImages();
    });

    // Instant Synchronous Load from Injected Data
    function loadInitialContent() {
      try {
        const initData = window.__INITIAL_DATA__;
        if (initData) {
          currentFilePath = initData.filePath || "";
          if (textarea) {
            textarea.value = initData.content || "";
          }
          
          pushHistory();

          const hasPersian = (initData.isRtl !== undefined) 
            ? initData.isRtl 
            : /[\u0600-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF]/.test(initData.content || "");
          setDirection(hasPersian);

          if (window.mermaid) {
            initMermaid();
          }
          updatePreview();
          setSavedStatus(true);
        }
      } catch (err) {
        console.error("Error loading initial document:", err);
      }
    }

    // Run synchronously on page load
    loadInitialContent();
  </script>
</body>
</html>
"""

class MarkdownEditorAPI:
    """
    Lean JS-Python bridge API for Markdown Editor Window.
    Contains ONLY safe callable methods to prevent pywebview object graph recursion.
    """
    def __init__(self, file_path):
        self.file_path = os.path.abspath(file_path)
        self.last_mtime = 0
        self.newline = "\n"
        self.has_bom = False
        self.dirty = False
        self._detect_file_format()

    def _detect_file_format(self):
        """Record mtime, dominant newline style and UTF-8 BOM so saves preserve them."""
        if not os.path.exists(self.file_path):
            return
        try:
            with open(self.file_path, "rb") as f:
                chunk = f.read(65536)
            self.has_bom = chunk.startswith(b"\xef\xbb\xbf")
            self.newline = "\r\n" if b"\r\n" in chunk else "\n"
            self.last_mtime = os.path.getmtime(self.file_path)
        except OSError:
            self.last_mtime = 0

    def set_dirty(self, dirty):
        self.dirty = bool(dirty)
        return {"success": True}

    def save_file(self, content, force=False):
        try:
            if not force and self.last_mtime and os.path.exists(self.file_path):
                try:
                    current_mtime = os.path.getmtime(self.file_path)
                except OSError:
                    current_mtime = self.last_mtime
                if current_mtime > self.last_mtime + 0.05:
                    return {
                        "success": False,
                        "conflict": True,
                        "error": "The file was modified on disk. Overwrite the external changes?",
                    }

            text = str(content).replace("\r\n", "\n")
            if self.newline == "\r\n":
                text = text.replace("\n", "\r\n")
            data = text.encode("utf-8")
            if self.has_bom:
                data = b"\xef\xbb\xbf" + data

            out_dir = os.path.dirname(self.file_path) or os.getcwd()
            fd, tmp_path = tempfile.mkstemp(dir=out_dir, prefix=".md_save_", suffix=".tmp")
            try:
                with os.fdopen(fd, "wb") as f:
                    f.write(data)
                    f.flush()
                    os.fsync(f.fileno())
                os.replace(tmp_path, self.file_path)
            except Exception:
                try:
                    os.unlink(tmp_path)
                except OSError:
                    pass
                raise

            self.last_mtime = os.path.getmtime(self.file_path)
            self.dirty = False
            return {"success": True, "message": "File saved successfully."}
        except Exception as e:
            return {"success": False, "error": f"Error saving file: {str(e)}"}

    def check_file_modified(self):
        try:
            if not os.path.exists(self.file_path):
                return {"success": False, "exists": False}
            current_mtime = os.path.getmtime(self.file_path)
            is_modified = (current_mtime > self.last_mtime + 0.05)
            return {
                "success": True,
                "is_modified": is_modified,
                "mtime": current_mtime
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    def reload_file(self):
        try:
            if not os.path.exists(self.file_path):
                return {"success": False, "error": "File does not exist on disk."}
            with open(self.file_path, "r", encoding="utf-8-sig") as f:
                content = f.read()
            self._detect_file_format()
            self.dirty = False
            return {
                "success": True,
                "content": content,
                "mtime": self.last_mtime
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    def reveal_in_folder(self):
        try:
            if os.path.exists(self.file_path):
                creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000) if sys.platform.startswith('win') else 0
                subprocess.Popen(["explorer", f"/select,{self.file_path}"], creationflags=creationflags)
                return {"success": True}
        except Exception as e:
            return {"success": False, "error": str(e)}

    def pick_image_file(self):
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes('-topmost', True)
            initial_dir = os.path.dirname(self.file_path) if self.file_path else os.getcwd()
            chosen = filedialog.askopenfilename(
                title="Select Image File",
                initialdir=initial_dir,
                filetypes=[
                    ("Image Files", "*.png;*.jpg;*.jpeg;*.webp;*.gif;*.svg;*.bmp"),
                    ("All Files", "*.*")
                ]
            )
            root.destroy()
            if not chosen:
                return {"success": False, "cancelled": True}
            
            try:
                doc_dir = os.path.dirname(self.file_path)
                rel = os.path.relpath(chosen, doc_dir).replace('\\', '/')
                path_to_use = rel if not rel.startswith('..') else chosen.replace('\\', '/')
            except Exception:
                path_to_use = chosen.replace('\\', '/')

            name = os.path.splitext(os.path.basename(chosen))[0]
            return {
                "success": True,
                "path": path_to_use,
                "name": name
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    @staticmethod
    def _looks_like_image(head, ext):
        """Cheap magic-byte check so the preview bridge cannot read arbitrary files."""
        if ext == 'png':
            return head.startswith(b'\x89PNG\r\n\x1a\n')
        if ext in ('jpg', 'jpeg'):
            return head.startswith(b'\xff\xd8\xff')
        if ext == 'gif':
            return head.startswith((b'GIF87a', b'GIF89a'))
        if ext == 'webp':
            return head.startswith(b'RIFF') and head[8:12] == b'WEBP'
        if ext == 'bmp':
            return head.startswith(b'BM')
        if ext == 'ico':
            return head.startswith(b'\x00\x00\x01\x00')
        if ext == 'svg':
            probe = head.lstrip(b'\xef\xbb\xbf \t\r\n').lower()
            return probe.startswith(b'<svg') or probe.startswith(b'<?xml')
        return False

    def get_image_data_uri(self, path):
        try:
            clean_path = path.strip().strip('<>').strip('"\'')
            if clean_path.lower().startswith('file:///'):
                clean_path = clean_path[8:]
            elif clean_path.lower().startswith('file://'):
                clean_path = clean_path[7:]

            clean_path = os.path.normpath(clean_path)
            if not os.path.isabs(clean_path):
                doc_dir = os.path.dirname(self.file_path) if self.file_path else os.getcwd()
                clean_path = os.path.normpath(os.path.join(doc_dir, clean_path))

            mime_map = {
                'png': 'image/png',
                'jpg': 'image/jpeg',
                'jpeg': 'image/jpeg',
                'webp': 'image/webp',
                'gif': 'image/gif',
                'svg': 'image/svg+xml',
                'bmp': 'image/bmp',
                'ico': 'image/x-icon'
            }
            ext = os.path.splitext(clean_path)[1].lower().lstrip('.')
            if ext not in mime_map:
                return {"success": False, "error": "Preview is limited to image files."}
            if os.path.isfile(clean_path):
                if os.path.getsize(clean_path) > 30 * 1024 * 1024:
                    return {"success": False, "error": "Image file too large for inline preview (>30MB)"}
                with open(clean_path, 'rb') as f:
                    head = f.read(4096)
                if not self._looks_like_image(head, ext):
                    return {"success": False, "error": "File content is not a valid image."}
                mime = mime_map[ext]
                with open(clean_path, 'rb') as f:
                    b64 = base64.b64encode(f.read()).decode('ascii')
                return {"success": True, "data_uri": f"data:{mime};base64,{b64}"}
            return {"success": False, "error": f"File not found: {clean_path}"}
        except Exception as e:
            return {"success": False, "error": str(e)}

    def get_mermaid_code(self):
        try:
            base_dir = os.path.dirname(os.path.abspath(__file__))
            mermaid_path = os.path.join(base_dir, "mermaid.min.js")
            if os.path.exists(mermaid_path):
                with open(mermaid_path, "r", encoding="utf-8") as f:
                    return f.read()
        except Exception:
            pass
        return ""

    def convert_file(self, engine="graphic", target="mobile", export_docx=True, export_pdf=True, mermaid_bt=False, mermaid_font_size=18):
        if isinstance(engine, dict):
            opts = engine
            engine = opts.get("engine", "graphic")
            target = opts.get("target", "mobile")
            export_docx = opts.get("export_docx", True)
            export_pdf = opts.get("export_pdf", True)
            mermaid_bt = opts.get("mermaid_bt", False)
            mermaid_font_size = opts.get("mermaid_font_size", 18)

        if not export_docx and not export_pdf:
            return {"success": False, "error": "Please select at least one output format (PDF or Word)."}
        try:
            parent_dir = os.path.dirname(os.path.abspath(__file__))
            if parent_dir not in sys.path:
                sys.path.insert(0, parent_dir)
            import md_Converter
            out_docx, out_pdf = md_Converter.convert_markdown_file(
                self.file_path, engine=engine, target=target, export_docx=export_docx, export_pdf=export_pdf, mermaid_bt=mermaid_bt, mermaid_font_size=mermaid_font_size
            )
            success = bool(out_docx or out_pdf)
            names = []
            if out_pdf:
                names.append(os.path.basename(out_pdf))
            if out_docx:
                names.append(os.path.basename(out_docx))
            return {
                "success": success,
                "docx": out_docx,
                "pdf": out_pdf,
                "message": f"Created: {', '.join(names)}" if names else "No files generated."
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    def copy_mermaid_image(self, code, font_size=18, is_bt=False):
        try:
            parent_dir = os.path.dirname(os.path.abspath(__file__))
            if parent_dir not in sys.path:
                sys.path.insert(0, parent_dir)
            import md_Converter

            if is_bt:
                code = md_Converter.invert_mermaid_direction(code)

            temp_dir = tempfile.gettempdir()
            temp_png = os.path.join(temp_dir, f"mermaid_clip_{os.getpid()}_{int(time.time()*1000)}.png")
            try:
                ok = md_Converter.render_mermaid_to_png(code, temp_png, font_size=font_size)
                if not ok or not os.path.isfile(temp_png):
                    return {"success": False, "error": "Failed to render Mermaid image."}
                clip_ok = copy_png_to_windows_clipboard(temp_png)
                if not clip_ok:
                    return {"success": False, "error": "Failed to access Windows clipboard."}
                return {"success": True}
            finally:
                if os.path.isfile(temp_png):
                    try:
                        os.remove(temp_png)
                    except Exception:
                        pass
        except Exception as e:
            return {"success": False, "error": str(e)}

    def save_mermaid_image(self, code, font_size=18, is_bt=False):
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            initial_dir = os.path.dirname(self.file_path) if self.file_path else os.getcwd()
            save_path = filedialog.asksaveasfilename(
                parent=root,
                title="ذخیره تصویر دیاگرام (Save Mermaid Diagram)",
                initialdir=initial_dir,
                initialfile="mermaid_diagram.png",
                filetypes=[("PNG Image", "*.png"), ("All Files", "*.*")],
                defaultextension=".png"
            )
            root.destroy()
            if not save_path:
                return {"success": False, "cancelled": True}

            parent_dir = os.path.dirname(os.path.abspath(__file__))
            if parent_dir not in sys.path:
                sys.path.insert(0, parent_dir)
            import md_Converter

            if is_bt:
                code = md_Converter.invert_mermaid_direction(code)

            ok = md_Converter.render_mermaid_to_png(code, save_path, font_size=font_size)
            if ok and os.path.isfile(save_path):
                return {"success": True, "path": save_path, "filename": os.path.basename(save_path)}
            else:
                return {"success": False, "error": "Failed to render diagram image."}
        except Exception as e:
            return {"success": False, "error": str(e)}


def copy_png_to_windows_clipboard(png_path):
    """Copies a rendered PNG image to Windows clipboard in both CF_DIB and CF_PNG formats."""
    try:
        with PILImage.open(png_path) as im:
            # Composite onto solid white background for messaging apps (Telegram, WhatsApp)
            bg = PILImage.new('RGB', im.size, (255, 255, 255))
            if im.mode == 'RGBA':
                bg.paste(im, mask=im.split()[3])
            else:
                bg.paste(im)

            dib_buf = io.BytesIO()
            bg.save(dib_buf, 'BMP')
            dib_data = dib_buf.getvalue()[14:]
            dib_buf.close()

            png_buf = io.BytesIO()
            bg.save(png_buf, 'PNG')
            png_data = png_buf.getvalue()
            png_buf.close()

        kernel32 = ctypes.windll.kernel32
        user32 = ctypes.windll.user32

        kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
        kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
        kernel32.GlobalLock.restype = wintypes.LPVOID
        kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
        kernel32.GlobalUnlock.restype = wintypes.BOOL
        kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]

        user32.OpenClipboard.restype = wintypes.BOOL
        user32.OpenClipboard.argtypes = [wintypes.HWND]
        user32.EmptyClipboard.restype = wintypes.BOOL
        user32.SetClipboardData.restype = wintypes.HANDLE
        user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
        user32.CloseClipboard.restype = wintypes.BOOL
        user32.RegisterClipboardFormatW.restype = wintypes.UINT
        user32.RegisterClipboardFormatW.argtypes = [wintypes.LPCWSTR]

        GMEM_MOVEABLE = 0x0002
        CF_DIB = 8
        CF_PNG = user32.RegisterClipboardFormatW('PNG')

        if not user32.OpenClipboard(None):
            return False
        user32.EmptyClipboard()

        # Set CF_DIB
        h_dib = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(dib_data))
        if h_dib:
            ptr = kernel32.GlobalLock(h_dib)
            if ptr:
                ctypes.memmove(ptr, dib_data, len(dib_data))
                kernel32.GlobalUnlock(h_dib)
                user32.SetClipboardData(CF_DIB, h_dib)

        # Set CF_PNG
        if CF_PNG:
            h_png = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(png_data))
            if h_png:
                ptr = kernel32.GlobalLock(h_png)
                if ptr:
                    ctypes.memmove(ptr, png_data, len(png_data))
                    kernel32.GlobalUnlock(h_png)
                    user32.SetClipboardData(CF_PNG, h_png)

        user32.CloseClipboard()
        return True
    except Exception as e:
        print(f"[editor_gui] Clipboard copy error: {e}")
        return False


def _json_for_script(payload):
    """Serialise a payload for inline <script> embedding without allowing tag breakout."""
    text = json.dumps(payload, ensure_ascii=True)
    return text.replace('<', '\\u003c').replace('>', '\\u003e').replace('&', '\\u0026')


def open_editor(file_path=None):
    """Launches the maximized pywebview Markdown editor window."""
    if file_path:
        file_path = file_path.strip().strip('"\'')
        if file_path.endswith('\\') and not os.path.exists(file_path):
            file_path = file_path.rstrip('\\').strip('"\'')

    if not file_path or not os.path.exists(file_path):
        root = tk.Tk()
        root.withdraw()
        file_path = filedialog.askopenfilename(
            title="انتخاب فایل مارک‌دان جهت ویرایش و تبدیل",
            filetypes=[("Markdown Files", "*.md;*.markdown"), ("All Files", "*.*")]
        )
        root.destroy()
        if not file_path:
            return
        file_path = file_path.strip().strip('"\'')
        if not os.path.exists(file_path):
            return

    if webview is None:
        try:
            from tkinter import messagebox
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("md_Converter", "'pywebview' is not installed. Please run: pip install pywebview")
            root.destroy()
        except Exception:
            pass
        return

    abs_path = os.path.abspath(file_path)
    base_dir = os.path.dirname(os.path.abspath(__file__))
    
    # Read file content upfront in Python for zero-latency instant rendering
    try:
        with open(abs_path, "r", encoding="utf-8-sig") as f:
            content = f.read()
    except Exception as e:
        content = f"# Error reading file\n\n{str(e)}"

    # Auto-detect Persian/RTL content using md_Converter's language detection
    is_rtl = False
    try:
        parent_dir = os.path.dirname(os.path.abspath(__file__))
        if parent_dir not in sys.path:
            sys.path.insert(0, parent_dir)
        import md_Converter
        is_rtl = md_Converter.is_rtl_text(content)
    except Exception:
        is_rtl = bool(any('\u0600' <= ch <= '\u06FF' for ch in content))

    # Prepare preloaded payload
    initial_payload = {
        "filePath": abs_path,
        "fileName": os.path.basename(abs_path),
        "content": content,
        "isRtl": is_rtl
    }
    payload_json = _json_for_script(initial_payload)

    has_mermaid = bool(re.search(r'```mermaid\b', content))

    # Embed marked.min.js for 100% offline isolation
    marked_path = os.path.join(base_dir, "marked.min.js")
    marked_code = ""
    if os.path.exists(marked_path):
        try:
            with open(marked_path, "r", encoding="utf-8") as f:
                marked_code = f.read()
        except Exception:
            pass

    # Embed KaTeX JS & CSS for 100% offline LaTeX math rendering
    katex_js_path = os.path.join(base_dir, "katex.min.js")
    katex_js_code = ""
    if os.path.exists(katex_js_path):
        try:
            with open(katex_js_path, "r", encoding="utf-8") as f:
                katex_js_code = f.read()
        except Exception:
            pass

    katex_css_path = os.path.join(base_dir, "katex.min.css")
    katex_css_code = ""
    if os.path.exists(katex_css_path):
        try:
            fonts_url = ("file:///" + os.path.join(base_dir, "fonts").replace("\\", "/") + "/").replace(" ", "%20")
            with open(katex_css_path, "r", encoding="utf-8") as f:
                katex_css_code = f.read().replace("url(fonts/", f"url({fonts_url}")
        except Exception:
            pass

    # Embed mermaid.min.js immediately only if document contains Mermaid blocks
    mermaid_code = ""
    if has_mermaid:
        mermaid_path = os.path.join(base_dir, "mermaid.min.js")
        if os.path.exists(mermaid_path):
            try:
                with open(mermaid_path, "r", encoding="utf-8") as f:
                    mermaid_code = f.read()
            except Exception:
                pass

    final_html = EDITOR_HTML
    if katex_css_code:
        final_html = final_html.replace(
            '<!-- KATEX_CSS_PLACEHOLDER -->',
            f'<style>\n{katex_css_code}\n</style>'
        )
    else:
        final_html = final_html.replace('<!-- KATEX_CSS_PLACEHOLDER -->', '')

    if katex_js_code:
        final_html = final_html.replace(
            '<!-- KATEX_JS_PLACEHOLDER -->',
            f'<script>\n{katex_js_code}\n</script>'
        )
    else:
        final_html = final_html.replace('<!-- KATEX_JS_PLACEHOLDER -->', '')

    if marked_code:
        final_html = final_html.replace(
            '<script src="marked.min.js"></script>',
            f'<script>\n{marked_code}\n</script>'
        )
    if mermaid_code:
        final_html = final_html.replace(
            '<script src="mermaid.min.js"></script>',
            f'<script>\n{mermaid_code}\n</script>'
        )
    else:
        final_html = final_html.replace(
            '<script src="mermaid.min.js"></script>',
            ''
        )

    # Inject preloaded data right into HTML head
    data_script = f"<script>window.__INITIAL_DATA__ = {payload_json};</script>"
    final_html = final_html.replace("<!-- INITIAL_DATA_PLACEHOLDER -->", data_script)

    # Clean API without any circular window references
    api = MarkdownEditorAPI(abs_path)
    title = f"Markdown Editor — {os.path.basename(abs_path)}"
    
    icon_path = os.path.join(base_dir, "app_icon.ico")
    if not os.path.exists(icon_path):
        icon_path = None

    # Write self-contained HTML to a temp file to bypass WebView2 2MB NavigateToString limit
    fd, temp_html_path = tempfile.mkstemp(prefix="md_editor_", suffix=".html")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(final_html)
    except Exception:
        try:
            os.close(fd)
        except OSError:
            pass
        raise

    # Open window with on_top=False for standard z-index behavior
    window = webview.create_window(
        title,
        url=temp_html_path,
        js_api=api,
        width=1280,
        height=850,
        min_size=(680, 480),
        on_top=False,
        maximized=True
    )

    def cleanup():
        try:
            if os.path.exists(temp_html_path):
                os.remove(temp_html_path)
        except Exception:
            pass

    def on_closing():
        if not api.dirty:
            return True
        if not sys.platform.startswith('win'):
            return True
        try:
            MB_YESNO = 0x04
            MB_ICONWARNING = 0x30
            result = ctypes.windll.user32.MessageBoxW(
                None,
                "You have unsaved changes.\n\nClose the editor and discard them?",
                "Markdown Editor",
                MB_YESNO | MB_ICONWARNING,
            )
            return result == 6  # IDYES
        except Exception:
            return True

    window.events.closed += cleanup
    window.events.closing += on_closing
    webview.start(icon=icon_path)
    cleanup()


if __name__ == '__main__':
    try:
        target = None
        if len(sys.argv) > 1:
            raw_target = " ".join(sys.argv[1:]).strip().strip('"\'')
            if raw_target.endswith('\\') and not os.path.exists(raw_target):
                raw_target = raw_target.rstrip('\\').strip('"\'')
            if os.path.isfile(raw_target):
                target = raw_target
            elif os.path.isfile(sys.argv[1].strip('"\'')):
                target = sys.argv[1].strip('"\'')
            else:
                target = raw_target
        open_editor(target)
    except Exception:
        try:
            import traceback
            from tkinter import messagebox
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("md_Converter Error", f"Startup error:\n{traceback.format_exc()}")
            root.destroy()
        except Exception:
            pass
