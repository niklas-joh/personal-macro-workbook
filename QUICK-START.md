# 🚀 Quick Start Guide

Get up and running with VBA development in VS Code in 5 minutes!

## ⚡ Super Quick Setup (5 minutes)

### 1. Enable Excel VBA Access
1. Open Excel → **File** → **Options** → **Customize Ribbon**
2. Check **Developer** tab
3. Go to **Developer** → **Macro Security** → **Trust Center Settings**
4. Check **"Trust access to the VBA project object model"**
5. **Restart Excel**

### 2. Create Personal Macro Workbook
1. In Excel, press **Alt + F11** (VBA Editor)
2. If no "PERSONAL.XLSB" exists:
   - **Developer** → **Record Macro**
   - Store in: **Personal Macro Workbook**
   - Stop recording immediately

### 3. Set PowerShell Policy
```powershell
# Run as Administrator
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

### 4. Open in VS Code
1. Open this folder in VS Code
2. Install recommended extensions when prompted
3. Open **workspace.code-workspace** for best experience

### 5. Test the Setup
1. Press **Ctrl+Shift+P** → **Tasks: Run Task**
2. Select **"VBA: Export from Excel"**
3. Your VBA code should appear in the folders!

## 🎯 Daily Workflow

### Option A: Manual Control
```
1. Edit VBA files in VS Code
2. Press Ctrl+Shift+I (Import to Excel)
3. Test in Excel
4. Repeat
```

### Option B: Auto-Sync
```
1. Press Ctrl+Shift+W (Start File Watcher)
2. Edit and save files in VS Code
3. Changes automatically sync to Excel
4. Test in Excel
```

### Option C: Smart Sync
```
1. Press Ctrl+Shift+S (Smart Sync)
2. Automatically detects what needs syncing
3. Test in Excel
```

## 🔧 Keyboard Shortcuts

| Shortcut | Action |
|----------|--------|
| `Ctrl+Shift+E` | Export from Excel |
| `Ctrl+Shift+I` | Import to Excel |
| `Ctrl+Shift+S` | Smart Sync |
| `Ctrl+Shift+W` | Start File Watcher |

## 📁 File Structure

```
personal-macro-workbook/
├── Modules/           ← Your .bas files (standard modules)
├── Classes/           ← Your .cls files (class modules)  
├── Forms/             ← Your .frm files (user forms)
├── Scripts/           ← PowerShell automation scripts
├── Backups/           ← Automatic backups
└── .vscode/           ← VS Code configuration
```

## 🆘 Troubleshooting

### "Cannot access VBA project"
- Ensure "Trust access to VBA project object model" is checked
- Restart Excel after changing settings

### "Execution policy" error
```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

### "PERSONAL.XLSB not found"
- Record a simple macro to create the file
- Choose "Personal Macro Workbook" as storage location

## 🎉 You're Ready!

1. **Edit** VBA files in VS Code with syntax highlighting
2. **Use snippets** (type `sub`, `func`, `prop`, etc.)
3. **Sync** changes with Excel using keyboard shortcuts
4. **Test** your macros in Excel
5. **Version control** with Git (optional)

---

**Need help?** Check [SETUP.md](SETUP.md) for detailed instructions.
