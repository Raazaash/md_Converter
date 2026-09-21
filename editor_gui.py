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
import tkinter as tk
from tkinter import filedialog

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
  <script src="marked.min.js"></script>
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

    .file-badge {
      background: var(--bg-surface);
      color: var(--text-main);
      font-size: 11px;
      padding: 3px 8px;
      border-radius: 6px;
      max-width: 320px;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      font-family: var(--font-mono);
      direction: ltr;
    }

    .save-status {
      font-size: 11px;
      padding: 2px 8px;
      border-radius: 9999px;
      font-weight: 600;
      display: flex;
      align-items: center;
      gap: 4px;
    }
    .status-saved {
      background: rgba(16, 185, 129, 0.15);
      color: var(--badge-green);
      border: 1px solid rgba(16, 185, 129, 0.3);
    }
    .status-unsaved {
      background: rgba(245, 158, 11, 0.15);
      color: var(--badge-amber);
      border: 1px solid rgba(245, 158, 11, 0.3);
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
      background: var(--bg-surface);
      border: 1px solid var(--border-color);
      border-radius: 6px;
      padding: 3px 6px;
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
      padding: 5px 10px;
      border-radius: 6px;
      border: 1px solid var(--border-color);
      background: var(--bg-secondary);
      color: var(--text-main);
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 5px;
      transition: all 0.15s ease;
      font-weight: 500;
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
      box-shadow: 0 0 0 1px rgba(37, 99, 235, 0.4);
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
    /* Convert Split Button & Popover */
    .convert-widget {
      position: relative;
      display: inline-flex;
    }
    .convert-btn-group {
      display: inline-flex;
      align-items: stretch;
      border-radius: 6px;
    }
    .convert-btn-group .btn-convert-main {
      border-top-right-radius: 0;
      border-bottom-right-radius: 0;
      border-right: 1px solid rgba(255, 255, 255, 0.22);
    }
    .convert-btn-group .btn-convert-arrow {
      border-top-left-radius: 0;
      border-bottom-left-radius: 0;
      padding: 5px 8px;
      font-size: 11px;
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
      justify-content: center;
      padding: 7px;
    }
    .btn-group {
      display: flex;
      background: var(--bg-surface);
      padding: 2px;
      border-radius: 6px;
      gap: 2px;
    }
    .btn-group .btn-icon {
      background: transparent;
      border: none;
      color: var(--text-muted);
      padding: 4px 10px;
      border-radius: 4px;
      font-size: 12px;
      cursor: pointer;
      font-weight: 500;
      transition: all 0.15s ease;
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
      border-right: 1px solid var(--border-color);
      background: var(--bg-editor);
      min-width: 240px;
      overflow: hidden;
      position: relative;
    }

    .workspace.rtl-layout .editor-pane {
      border-right: none;
      border-left: 1px solid var(--border-color);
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
      user-select: text;
      white-space: pre-wrap;
      overflow-y: auto;
      tab-size: 2;
    }

    .preview-pane {
      flex: 1;
      background: var(--bg-preview);
      padding: 24px 32px;
      overflow: auto;
      min-width: 240px;
      user-select: text;
      direction: rtl;
      line-height: 1.85;
      font-family: var(--font-persian);
      font-size: var(--preview-font-size, 14px);
      position: relative;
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
      unicode-bidi: plaintext;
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
    }
    .preview-pane pre {
      background: #020617;
      border: 1px solid var(--border-color);
      border-radius: 8px;
      padding: 14px;
      margin: 14px 0;
      overflow-x: auto;
      direction: ltr;
      text-align: left;
    }
    .preview-pane pre code {
      background: transparent;
      padding: 0;
      color: #e2e8f0;
      display: block;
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
      cursor: col-resize;
      user-select: none;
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
    .mode-editor-only .editor-pane { border: none !important; }
    .mode-preview-only .editor-pane { display: none !important; }
  </style>
</head>
<body data-theme="dark">

  <!-- Header Bar -->
  <header>
    <div class="header-left">
      <span class="save-status status-saved" id="lbl-save-status">● Saved</span>
    </div>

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
        <button class="btn-icon active" id="btn-mode-split" title="Side-by-side view">Split</button>
        <button class="btn-icon" id="btn-mode-editor" title="Editor only">Editor</button>
        <button class="btn-icon" id="btn-mode-preview" title="Preview only">Preview</button>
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
      <button class="btn" id="btn-open-folder" title="Reveal in File Explorer">📂 Folder</button>
      <div class="convert-widget" id="convert-widget">
        <div class="convert-btn-group">
          <button class="btn btn-teal btn-convert-main" id="btn-convert" title="Convert document">🚀 Convert</button>
          <button class="btn btn-teal btn-convert-arrow" id="btn-convert-settings" title="Conversion Settings">⚙️</button>
        </div>

        <div class="convert-popover" id="convert-popover">
          <div class="popover-header">
            <span class="popover-title">⚙️ Conversion Settings</span>
            <button class="popover-close" id="btn-close-popover" title="Close">✕</button>
          </div>

          <div class="popover-section">
            <span class="section-label">Engine / Template</span>
            <div class="option-pill-group" id="group-engine">
              <button type="button" class="option-pill" data-engine="graphic">
                <span class="pill-title">Modern Graphic</span>
                <span class="pill-desc">HTML/Edge Engine</span>
              </button>
              <button type="button" class="option-pill" data-engine="word">
                <span class="pill-title">Classic Office</span>
                <span class="pill-desc">Word Automation</span>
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

          <div class="popover-footer">
            <button class="btn btn-teal btn-popover-convert" id="btn-popover-convert">🚀 Convert Now</button>
          </div>
        </div>
      </div>
      <button class="btn btn-primary" id="btn-save" title="Save document (Ctrl+S)">💾 Save</button>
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
  <div class="workspace" id="workspace">
    <div class="editor-pane">
      <textarea id="editor-textarea" spellcheck="false" placeholder="Type or paste Markdown content here..."></textarea>
    </div>
    <div class="preview-pane" id="preview-pane"></div>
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
    const lblSaveStatus = document.getElementById('lbl-save-status');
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

    // Setup marked custom renderer for block-aware data-line tracking
    if (window.marked && typeof window.marked.use === 'function') {
      window.marked.use({
        breaks: true,
        gfm: true,
        renderer: {
          heading(t) {
            const html = window.marked.Renderer.prototype.heading.call(this, t);
            return t.line !== undefined ? html.replace(/^<h([1-6])/, `<h$1 data-line="${t.line}"`) : html;
          },
          table(t) {
            const html = window.marked.Renderer.prototype.table.call(this, t);
            return t.line !== undefined ? html.replace(/^<table/, `<table data-line="${t.line}"`) : html;
          },
          code(t) {
            const html = window.marked.Renderer.prototype.code.call(this, t);
            return t.line !== undefined ? html.replace(/^<pre/, `<pre data-line="${t.line}"`) : html;
          },
          blockquote(t) {
            const html = window.marked.Renderer.prototype.blockquote.call(this, t);
            return t.line !== undefined ? html.replace(/^<blockquote/, `<blockquote data-line="${t.line}"`) : html;
          },
          hr(t) {
            const html = window.marked.Renderer.prototype.hr.call(this, t);
            return t.line !== undefined ? html.replace(/^<hr/, `<hr data-line="${t.line}"`) : html;
          },
          paragraph(t) {
            const html = window.marked.Renderer.prototype.paragraph.call(this, t);
            return t.line !== undefined ? html.replace(/^<p/, `<p data-line="${t.line}"`) : html;
          },
          list(t) {
            const html = window.marked.Renderer.prototype.list.call(this, t);
            return t.line !== undefined ? html.replace(/^<(ul|ol)/, `<$1 data-line="${t.line}"`) : html;
          },
          image(t) {
            const html = window.marked.Renderer.prototype.image.call(this, t);
            return t.line !== undefined ? html.replace(/^<img/, `<img data-line="${t.line}"`) : html;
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

    function setSavedStatus(saved) {
      isDirty = !saved;
      if (saved) {
        lblSaveStatus.textContent = "● Saved";
        lblSaveStatus.className = "save-status status-saved";
      } else {
        lblSaveStatus.textContent = "● Unsaved *";
        lblSaveStatus.className = "save-status status-unsaved";
      }
    }

    function escapeHtml(text) {
      const div = document.createElement('div');
      div.textContent = text;
      return div.innerHTML;
    }

    // Process GitHub callouts and badges (preserving data-line markers)
    function enhanceMarkdownHTML(html) {
      html = html.replace(/<blockquote(\s+data-line="[^"]*")?>\s*<p(\s+data-line="[^"]*")?>\s*\[!(NOTE|INFO)\]\s*([\s\S]*?)<\/p>\s*<\/blockquote>/gi, (m, bqLine, pLine, t, content) => {
        const lineAttr = bqLine || pLine || '';
        return `<div class="callout callout-note"${lineAttr}><div class="callout-title">ℹ️ Note</div><p>${content}</p></div>`;
      });
      html = html.replace(/<blockquote(\s+data-line="[^"]*")?>\s*<p(\s+data-line="[^"]*")?>\s*\[!TIP\]\s*([\s\S]*?)<\/p>\s*<\/blockquote>/gi, (m, bqLine, pLine, content) => {
        const lineAttr = bqLine || pLine || '';
        return `<div class="callout callout-tip"${lineAttr}><div class="callout-title">💡 Tip</div><p>${content}</p></div>`;
      });
      html = html.replace(/<blockquote(\s+data-line="[^"]*")?>\s*<p(\s+data-line="[^"]*")?>\s*\[!WARNING\]\s*([\s\S]*?)<\/p>\s*<\/blockquote>/gi, (m, bqLine, pLine, content) => {
        const lineAttr = bqLine || pLine || '';
        return `<div class="callout callout-warning"${lineAttr}><div class="callout-title">⚠️ Warning</div><p>${content}</p></div>`;
      });
      html = html.replace(/<blockquote(\s+data-line="[^"]*")?>\s*<p(\s+data-line="[^"]*")?>\s*\[!(CAUTION|DANGER)\]\s*([\s\S]*?)<\/p>\s*<\/blockquote>/gi, (m, bqLine, pLine, t, content) => {
        const lineAttr = bqLine || pLine || '';
        return `<div class="callout callout-caution"${lineAttr}><div class="callout-title">🛑 Caution</div><p>${content}</p></div>`;
      });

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

    function updatePreview() {
      const text = textarea.value;
      const normalizedText = normalizeMarkdownMedia(text);
      if (window.marked) {
        try {
          if (typeof window.marked.lexer === 'function' && typeof window.marked.parser === 'function') {
            const tokens = window.marked.lexer(normalizedText);
            let line = 0;
            for (let i = 0; i < tokens.length; i++) {
              tokens[i].line = line;
              line += (tokens[i].raw.match(/\n/g) || []).length;
            }
            const rawHtml = window.marked.parser(tokens);
            preview.innerHTML = enhanceMarkdownHTML(rawHtml);
          } else if (typeof window.marked.parse === 'function') {
            const rawHtml = window.marked.parse(normalizedText);
            preview.innerHTML = enhanceMarkdownHTML(rawHtml);
          }
        } catch(e) {
          preview.innerHTML = `<pre style="white-space: pre-wrap;">${escapeHtml(text)}</pre>`;
        }
      } else {
        preview.innerText = text;
      }
      resolvePreviewImages();
      if (searchInput && searchInput.value) {
        highlightPreview(searchInput.value, currentMatchIndex);
      }
      initTableResizers();
      updateStats();
      syncPreviewToEditor();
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
        saveDocument();
        return;
      }

      // Ctrl + R or F5 -> Reload from disk
      if ((isCtrlOrCmd && (code === 'KeyR' || key === 'r' || key === 'ق')) || e.key === 'F5') {
        e.preventDefault();
        reloadFromDisk(false);
        return;
      }

      // Ctrl + Z / Ctrl + Shift + Z -> Undo / Redo
      if (isCtrlOrCmd && (code === 'KeyZ' || key === 'z' || key === 'ظ')) {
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
      preview.style.direction = isRTL ? 'rtl' : 'ltr';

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

    // View Modes
    const btnModeSplit = document.getElementById('btn-mode-split');
    const btnModeEditor = document.getElementById('btn-mode-editor');
    const btnModePreview = document.getElementById('btn-mode-preview');

    function setViewMode(mode) {
      workspace.className = 'workspace ' + (isRTL ? 'rtl-layout ' : '') + 
        (mode === 'editor' ? 'mode-editor-only' : mode === 'preview' ? 'mode-preview-only' : '');
      btnModeSplit.classList.toggle('active', mode === 'split');
      btnModeEditor.classList.toggle('active', mode === 'editor');
      btnModePreview.classList.toggle('active', mode === 'preview');
      if (mode === 'split') {
        syncPreviewToEditor();
      }
    }
    btnModeSplit.addEventListener('click', () => setViewMode('split'));
    btnModeEditor.addEventListener('click', () => setViewMode('editor'));
    btnModePreview.addEventListener('click', () => setViewMode('preview'));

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

    // --- Smart Block-Aware Two-Way Synchronized Scrolling ---
    let scrollSource = null;
    let scrollTimer = null;

    function getEditorTotalLines() {
      return (textarea.value.match(/\n/g) || []).length + 1;
    }

    function getPreviewMarkers() {
      const els = preview.querySelectorAll('[data-line]');
      const markers = [];
      const previewRect = preview.getBoundingClientRect();
      const previewTop = previewRect.top;
      const currentScroll = preview.scrollTop;

      for (let i = 0; i < els.length; i++) {
        const el = els[i];
        const line = parseFloat(el.getAttribute('data-line'));
        if (!isNaN(line)) {
          const rect = el.getBoundingClientRect();
          const top = rect.top - previewTop + currentScroll;
          markers.push({ line, top });
        }
      }
      markers.sort((a, b) => a.line - b.line);
      return markers;
    }

    function syncPreviewToEditor() {
      if (scrollSource === preview) return;
      if (workspace.classList.contains('mode-editor-only') || workspace.classList.contains('mode-preview-only')) return;

      const totalLines = getEditorTotalLines();
      const editorMax = textarea.scrollHeight - textarea.clientHeight;
      const previewMax = preview.scrollHeight - preview.clientHeight;
      if (editorMax <= 0 || previewMax <= 0 || totalLines <= 1) return;

      // Current line at top of textarea viewport
      const currentLine = (textarea.scrollTop / editorMax) * (totalLines - 1);
      const markers = getPreviewMarkers();

      if (!markers.length) {
        preview.scrollTop = (textarea.scrollTop / editorMax) * previewMax;
        return;
      }

      let targetTop = 0;
      if (currentLine <= markers[0].line) {
        if (markers[0].line <= 0) {
          targetTop = 0;
        } else {
          targetTop = (currentLine / markers[0].line) * markers[0].top;
        }
      } else if (currentLine >= markers[markers.length - 1].line) {
        const last = markers[markers.length - 1];
        const remainingLines = (totalLines - 1) - last.line;
        if (remainingLines <= 0) {
          targetTop = previewMax;
        } else {
          const ratio = (currentLine - last.line) / remainingLines;
          targetTop = last.top + ratio * (preview.scrollHeight - last.top);
        }
      } else {
        let prev = markers[0];
        let next = markers[markers.length - 1];
        for (let i = 0; i < markers.length - 1; i++) {
          if (markers[i].line <= currentLine && markers[i + 1].line > currentLine) {
            prev = markers[i];
            next = markers[i + 1];
            break;
          }
        }
        const lineSpan = next.line - prev.line;
        const ratio = lineSpan > 0 ? (currentLine - prev.line) / lineSpan : 0;
        targetTop = prev.top + ratio * (next.top - prev.top);
      }

      preview.scrollTop = Math.min(previewMax, Math.max(0, targetTop));
    }

    function syncEditorFromPreview() {
      if (scrollSource === textarea) return;
      if (workspace.classList.contains('mode-editor-only') || workspace.classList.contains('mode-preview-only')) return;

      const totalLines = getEditorTotalLines();
      const editorMax = textarea.scrollHeight - textarea.clientHeight;
      const previewMax = preview.scrollHeight - preview.clientHeight;
      if (editorMax <= 0 || previewMax <= 0 || totalLines <= 1) return;

      const currentTop = preview.scrollTop;
      const markers = getPreviewMarkers();

      if (!markers.length) {
        textarea.scrollTop = (currentTop / previewMax) * editorMax;
        return;
      }

      let targetLine = 0;
      if (currentTop <= markers[0].top) {
        if (markers[0].top <= 0) {
          targetLine = 0;
        } else {
          targetLine = (currentTop / markers[0].top) * markers[0].line;
        }
      } else if (currentTop >= markers[markers.length - 1].top) {
        const last = markers[markers.length - 1];
        const remainingPixels = preview.scrollHeight - last.top;
        const ratio = remainingPixels > 0 ? (currentTop - last.top) / remainingPixels : 1;
        targetLine = last.line + ratio * ((totalLines - 1) - last.line);
      } else {
        let prev = markers[0];
        let next = markers[markers.length - 1];
        for (let i = 0; i < markers.length - 1; i++) {
          if (markers[i].top <= currentTop && markers[i + 1].top > currentTop) {
            prev = markers[i];
            next = markers[i + 1];
            break;
          }
        }
        const pixelSpan = next.top - prev.top;
        const ratio = pixelSpan > 0 ? (currentTop - prev.top) / pixelSpan : 0;
        targetLine = prev.line + ratio * (next.line - prev.line);
      }

      const targetScroll = (targetLine / (totalLines - 1)) * editorMax;
      textarea.scrollTop = Math.min(editorMax, Math.max(0, targetScroll));
    }

    function handleEditorScroll() {
      if (scrollSource && scrollSource !== textarea) return;
      scrollSource = textarea;
      clearTimeout(scrollTimer);

      syncPreviewToEditor();

      scrollTimer = setTimeout(() => {
        scrollSource = null;
      }, 50);
    }

    function handlePreviewScroll() {
      if (scrollSource && scrollSource !== preview) return;
      scrollSource = preview;
      clearTimeout(scrollTimer);

      syncEditorFromPreview();

      scrollTimer = setTimeout(() => {
        scrollSource = null;
      }, 50);
    }

    textarea.addEventListener('scroll', handleEditorScroll, { passive: true });
    preview.addEventListener('scroll', handlePreviewScroll, { passive: true });

    // Theme Toggle
    document.getElementById('btn-theme-toggle').addEventListener('click', () => {
      const cur = document.body.getAttribute('data-theme');
      document.body.setAttribute('data-theme', cur === 'dark' ? 'light' : 'dark');
    });

    // Save File logic
    async function saveDocument() {
      const api = window.pywebview && window.pywebview.api;
      if (!api) {
        showToast("Backend connection is initializing...", false);
        return;
      }
      try {
        const res = await api.save_file(textarea.value);
        if (res && res.success) {
          setSavedStatus(true);
          showToast(res.message || "File saved successfully");
        } else {
          showToast((res && res.error) || "Error saving file", false);
        }
      } catch (err) {
        showToast("Error saving file: " + err, false);
      }
    }
    document.getElementById('btn-save').addEventListener('click', saveDocument);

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
          setSavedStatus(true);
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
      if (isCheckingDisk || isReloading) return;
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
      docx: storageGet('md_conv_docx', 'true') !== 'false'
    };

    const convertWidget = document.getElementById('convert-widget');
    const convertPopover = document.getElementById('convert-popover');
    const btnConvertSettings = document.getElementById('btn-convert-settings');
    const btnClosePopover = document.getElementById('btn-close-popover');
    const btnPopoverConvert = document.getElementById('btn-popover-convert');
    const chkPdf = document.getElementById('chk-export-pdf');
    const chkDocx = document.getElementById('chk-export-docx');

    function syncConvertUI() {
      try {
        document.querySelectorAll('#group-engine .option-pill').forEach(pill => {
          pill.classList.toggle('active', pill.getAttribute('data-engine') === convertConfig.engine);
        });
        document.querySelectorAll('#group-target .option-pill').forEach(pill => {
          pill.classList.toggle('active', pill.getAttribute('data-target') === convertConfig.target);
        });
        if (chkPdf) chkPdf.checked = convertConfig.pdf;
        if (chkDocx) chkDocx.checked = convertConfig.docx;

        const formats = [];
        if (convertConfig.pdf) formats.push('PDF');
        if (convertConfig.docx) formats.push('Word');
        const formatStr = formats.length ? formats.join(' & ') : 'None';
        const engStr = convertConfig.engine === 'graphic' ? 'Modern Graphic' : 'Classic Word';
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

    if (btnConvertSettings && convertPopover) {
      btnConvertSettings.addEventListener('click', (e) => {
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
      if (!convertConfig.pdf && !convertConfig.docx) {
        showToast("Please select at least one format (PDF or Word) in settings", false);
        return;
      }
      if (convertPopover) convertPopover.classList.remove('show');
      if (isDirty) {
        await saveDocument();
      }
      const api = window.pywebview && window.pywebview.api;
      if (api) {
        showToast("Starting conversion engine...", true);
        const res = await api.convert_file({
          engine: convertConfig.engine,
          target: convertConfig.target,
          export_docx: convertConfig.docx,
          export_pdf: convertConfig.pdf
        });
        if (res && res.success) {
          showToast(res.message || "Document converted successfully!", true);
        } else {
          showToast((res && res.error) || "Conversion failed", false);
        }
      }
    }

    const btnMainConvert = document.getElementById('btn-convert');
    if (btnMainConvert) btnMainConvert.addEventListener('click', executeConversion);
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
        const walker = document.createTreeWalker(preview, NodeFilter.SHOW_TEXT, null, false);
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
        self.last_mtime = os.path.getmtime(self.file_path) if os.path.exists(self.file_path) else 0

    def save_file(self, content):
        try:
            with open(self.file_path, "w", encoding="utf-8") as f:
                f.write(content)
            self.last_mtime = os.path.getmtime(self.file_path) if os.path.exists(self.file_path) else 0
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
            with open(self.file_path, "r", encoding="utf-8") as f:
                content = f.read()
            self.last_mtime = os.path.getmtime(self.file_path) if os.path.exists(self.file_path) else 0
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
                subprocess.Popen(f'explorer /select,"{self.file_path}"', creationflags=creationflags)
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

            if os.path.isfile(clean_path):
                if os.path.getsize(clean_path) > 30 * 1024 * 1024:
                    return {"success": False, "error": "Image file too large for inline preview (>30MB)"}
                ext = os.path.splitext(clean_path)[1].lower().lstrip('.')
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
                mime = mime_map.get(ext, 'image/jpeg')
                with open(clean_path, 'rb') as f:
                    b64 = base64.b64encode(f.read()).decode('ascii')
                return {"success": True, "data_uri": f"data:{mime};base64,{b64}"}
            return {"success": False, "error": f"File not found: {clean_path}"}
        except Exception as e:
            return {"success": False, "error": str(e)}

    def convert_file(self, engine="graphic", target="mobile", export_docx=True, export_pdf=True):
        if isinstance(engine, dict):
            opts = engine
            engine = opts.get("engine", "graphic")
            target = opts.get("target", "mobile")
            export_docx = opts.get("export_docx", True)
            export_pdf = opts.get("export_pdf", True)

        if not export_docx and not export_pdf:
            return {"success": False, "error": "Please select at least one output format (PDF or Word)."}
        try:
            parent_dir = os.path.dirname(os.path.abspath(__file__))
            if parent_dir not in sys.path:
                sys.path.insert(0, parent_dir)
            import md_Converter
            out_docx, out_pdf = md_Converter.convert_markdown_file(
                self.file_path, engine=engine, target=target, export_docx=export_docx, export_pdf=export_pdf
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
        with open(abs_path, "r", encoding="utf-8") as f:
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
    payload_json = json.dumps(initial_payload)

    # Embed marked.min.js for 100% offline isolation
    marked_path = os.path.join(base_dir, "marked.min.js")
    marked_code = ""
    if os.path.exists(marked_path):
        try:
            with open(marked_path, "r", encoding="utf-8") as f:
                marked_code = f.read()
        except Exception:
            pass

    final_html = EDITOR_HTML
    if marked_code:
        final_html = final_html.replace(
            '<script src="marked.min.js"></script>',
            f'<script>\n{marked_code}\n</script>'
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

    # Open window with on_top=False for standard z-index behavior
    webview.create_window(
        title,
        html=final_html,
        js_api=api,
        width=1280,
        height=850,
        min_size=(680, 480),
        on_top=False,
        maximized=True
    )
    webview.start(icon=icon_path)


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
    except Exception as exc:
        try:
            import traceback
            from tkinter import messagebox
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("md_Converter Error", f"Startup error:\n{traceback.format_exc()}")
            root.destroy()
        except Exception:
            pass
