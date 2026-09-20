# نحوه تنظیم در VS Code (افزونه Open in External App)

تنظیمات زیر را داخل فایل settings.json در VS Code قرار دهید:

```json
"openInExternalApp.openMapper": [
  {
    "extensionName": [
      "md",
      "markdown"
    ],
    "apps": [
      {
        "title": "md_Converter GUI",
        "shellCommand": "start \"\" \"C:\\Users\\aliak\\AppData\\Local\\Programs\\Python\\Python311\\pythonw.exe\" \"D:\\Apps\\_Other_Tools\\md_Converter\\editor_gui.py\" \"${file}\""
      }
    ]
  }
]
```

### مسیرهای احتمالی:

**VS Code:**
```text
C:\Users\aliak\AppData\Roaming\Code\User\settings.json
```

**Antigravity IDE:**
```text
C:\Users\aliak\AppData\Roaming\Antigravity IDE\User\settings.json
```

**پروفایل Antigravity:**
```text
C:\Users\aliak\AppData\Roaming\Antigravity\User\settings.json
```

اکنون با انتخاب گزینه "Open in External App" روی هر فایل `.md` در VS Code، پنجره ویرایشگر در کنار برنامه باز می‌شود.
