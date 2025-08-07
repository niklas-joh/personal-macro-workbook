# Personal Macro Workbook - VBA Development

This repository contains VBA code for Excel's Personal Macro Workbook (PERSONAL.XLSB), organized for development in Visual Studio Code.

## 🚀 Quick Start

1. **Setup**: Run the setup script (one-time setup)
2. **Export**: Run export script to export current VBA code
3. **Edit**: Edit `.bas` and `.cls` files in VS Code
4. **Import**: Run import script to import changes back to Excel
5. **Sync**: Run sync script for smart bidirectional sync

## 📁 Folder Structure

- `Modules/` - Standard VBA modules (`.bas` files)
- `Classes/` - Class modules (`.cls` files) 
- `Forms/` - User forms (`.frm` files)
- `Scripts/` - PowerShell automation scripts
- `Backups/` - Automatic backups of PERSONAL.XLSB
- `.vscode/` - VS Code configuration

## ⚡ VS Code Features

- **Syntax highlighting** for VBA code
- **Custom tasks** (Ctrl+Shift+P → Tasks: Run Task)
- **Keyboard shortcuts**:
  - `Ctrl+Shift+E` - Export from Excel
  - `Ctrl+Shift+I` - Import to Excel  
  - `Ctrl+Shift+S` - Smart sync
  - `Ctrl+Shift+W` - Start file watcher
- **Snippets** for common VBA patterns
- **Spell checking** for comments and strings

## 🔧 Available Tasks

| Task | Description | Shortcut |
|------|-------------|----------|
| VBA: Export from Excel | Export VBA → Files | `Ctrl+Shift+E` |
| VBA: Import to Excel | Import Files → VBA | `Ctrl+Shift+I` |
| VBA: Smart Sync | Smart sync (auto-detect) | `Ctrl+Shift+S` |
| VBA: Start File Watcher | Watch files, auto-import | `Ctrl+Shift+W` |
| VBA: Compare Files vs Excel | Compare current state | - |

## 🔄 Workflow

1. **Development in VS Code**:
   - Edit VBA files with full syntax highlighting
   - Use snippets for faster coding
   - Leverage VS Code's search/replace across files
   
2. **Testing in Excel**:
   - Import changes: Run "VBA: Import to Excel" task or `Ctrl+Shift+I`
   - Test your macros in Excel
   - Export if you made changes in Excel: Run "VBA: Export from Excel" task

3. **File Watching** (optional):
   - Run "VBA: Start File Watcher" task to auto-import when files change
   - Edit and save in VS Code → automatically imports to Excel

## 🛠️ Requirements

- Excel 2016 or later
- PowerShell 5.0 or later  
- VS Code with recommended extensions

## 📝 Notes

- PERSONAL.XLSB is automatically backed up before imports
- The system handles module removal/recreation safely
- Use `git` for version control of your VBA code
- File watcher provides real-time sync during development

## 🚀 Initial Setup Instructions

See [SETUP.md](SETUP.md) for detailed setup instructions.

---

*This setup enables modern development practices for VBA code while maintaining full Excel compatibility.*
