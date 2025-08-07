# Personal Macro Workbook Setup Instructions

Follow these steps to set up your VBA development environment with VS Code.

## Prerequisites

1. **Excel 2016 or later** installed
2. **PowerShell 5.0 or later** (usually pre-installed on Windows 10/11)
3. **Visual Studio Code** installed
4. **Git** (optional, for version control)

## Step 1: Enable Excel Developer Features

1. Open Excel
2. Go to **File** → **Options** → **Customize Ribbon**
3. Check **Developer** in the right panel to enable the Developer tab
4. Click **OK**

## Step 2: Enable VBA Project Access

1. In Excel, go to **Developer** tab → **Macro Security**
2. Click **Macro Settings** and select **Enable all macros**
3. Go to **Trust Center Settings** → **Macro Settings**
4. Check **Trust access to the VBA project object model**
5. Click **OK** and restart Excel

## Step 3: Create Personal Macro Workbook

1. In Excel, press **Alt + F11** to open VBA Editor
2. If you don't see "PERSONAL.XLSB" in the Project Explorer:
   - Record a simple macro (Developer tab → Record Macro)
   - Choose "Personal Macro Workbook" as the store location
   - Stop recording immediately
   - This creates the PERSONAL.XLSB file

## Step 4: Install VS Code Extensions

1. Open VS Code
2. Install these recommended extensions:
   - **VBA** by `serkonda7.vscode-vba` (VBA syntax highlighting and language support)
   - **PowerShell** by `ms-vscode.powershell`
   - **GitLens** by `eamodio.gitlens` (if using Git)
   - **Todo Tree** by `gruntfuggly.todo-tree`

## Step 5: Set Up Project Structure

1. **Download/Clone this project** to your desired location
2. **Open the project folder** in VS Code
3. The folder structure should look like:
   ```
   personal-macro-workbook/
   ├── .vscode/           # VS Code configuration
   ├── Scripts/           # PowerShell automation scripts
   ├── Modules/           # VBA modules (.bas files)
   ├── Classes/           # VBA classes (.cls files)
   ├── Forms/             # VBA forms (.frm files)
   ├── Backups/           # Automatic backups
   └── README.md
   ```

## Step 6: Configure PowerShell Execution Policy

### Option A: With Administrator Access (Recommended)
1. Open PowerShell as Administrator
2. Run: `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`
3. Type `Y` to confirm

### Option B: Without Administrator Access
If you cannot run PowerShell as Administrator, you can still configure the execution policy for your user account:

1. Open PowerShell as a regular user (not Administrator)
2. Run: `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`
3. Type `Y` to confirm

### Option C: If Execution Policy is Overridden
If you see an error message like "the setting is overridden by a policy defined at a more specific scope", this means your system has a group policy or machine-level policy that overrides user settings:

1. First, check your current execution policy settings:
   ```powershell
   Get-ExecutionPolicy -List
   ```

2. **Good News!** If your output shows something like this, your scripts will work perfectly:
   ```
   Scope ExecutionPolicy
   ----- ---------------
   MachinePolicy    Unrestricted
   UserPolicy       Undefined
   Process          Undefined
   CurrentUser      RemoteSigned
   LocalMachine     Unrestricted
   ```
   
   The "MachinePolicy: Unrestricted" means your system administrator has configured the machine to allow script execution. You can safely ignore the warning message and proceed to Step 7.

3. If the effective policy shows "Restricted" or "AllSigned" at the MachinePolicy level, you may need to:
   - Contact your system administrator to modify the group policy, OR
   - Use the bypass method when running scripts:
     ```powershell
     PowerShell -ExecutionPolicy Bypass -File "Scripts\vba-export.ps1"
     ```

**Note:** The `-Scope CurrentUser` parameter allows you to set the execution policy for your user account without requiring Administrator privileges. This setting only affects your user profile and won't impact other users on the system.

## Step 7: Test the Setup

1. In VS Code, open the Command Palette (`Ctrl+Shift+P`)
2. Type "Tasks: Run Task"
3. Select "VBA: Export from Excel"
4. This should export your current VBA code to the `Modules/`, `Classes/`, and `Forms/` folders

## Step 8: Verify File Locations

The scripts will look for PERSONAL.XLSB in these locations (in order):
1. `%APPDATA%\Microsoft\Excel\XLSTART\PERSONAL.XLSB`
2. `%USERPROFILE%\AppData\Roaming\Microsoft\Excel\XLSTART\PERSONAL.XLSB`

If your PERSONAL.XLSB is elsewhere, you may need to modify the script paths.

## Daily Workflow

### Option 1: Manual Sync
1. **Export from Excel**: `Ctrl+Shift+E` or run "VBA: Export from Excel" task
2. **Edit in VS Code**: Modify `.bas`, `.cls`, or `.frm` files
3. **Import to Excel**: `Ctrl+Shift+I` or run "VBA: Import to Excel" task
4. **Test in Excel**: Run your macros to verify they work

### Option 2: Auto-Sync (File Watcher)
1. **Start File Watcher**: `Ctrl+Shift+W` or run "VBA: Start File Watcher" task
2. **Edit in VS Code**: Save files and they automatically import to Excel
3. **Test in Excel**: Changes are immediately available

### Option 3: Smart Sync
1. **Smart Sync**: `Ctrl+Shift+S` or run "VBA: Smart Sync" task
2. This automatically detects whether to export or import based on file timestamps

## Troubleshooting

### Common Issues

1. **"Cannot access VBA project"**
   - Ensure "Trust access to the VBA project object model" is enabled
   - Restart Excel after changing trust settings

2. **"PowerShell execution policy error"**
   - Run PowerShell as Administrator
   - Execute: `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`

3. **"PERSONAL.XLSB not found"**
   - Create a simple macro first to generate the file
   - Check the file location matches what the scripts expect

4. **"Module not found" errors**
   - Ensure the Modules/, Classes/, and Forms/ folders exist
   - Run the export task first to create initial files

### Getting Help

- Check the VS Code Output panel for detailed error messages
- Use `Ctrl+Shift+P` → "Developer: Reload Window" if VS Code becomes unresponsive
- Verify PowerShell scripts have the correct execution policy

## Advanced Configuration

### Custom Keyboard Shortcuts
The project includes these shortcuts by default:
- `Ctrl+Shift+E` - Export from Excel
- `Ctrl+Shift+I` - Import to Excel
- `Ctrl+Shift+S` - Smart Sync
- `Ctrl+Shift+W` - Start File Watcher

### Git Integration (Optional)
1. Initialize Git repository: `git init`
2. Add `.gitignore` (already included)
3. Commit your VBA code: `git add .` and `git commit -m "Initial VBA code"`

### Backup Strategy
- Automatic backups are created in the `Backups/` folder before each import
- Keep multiple versions for safety
- Consider using Git for version control

---

## Next Steps

Once setup is complete:
1. Export your existing VBA code
2. Start editing in VS Code with syntax highlighting
3. Use the provided snippets for faster development
4. Import changes back to Excel for testing

**Happy VBA coding in VS Code! 🚀**
