# Reopener

**Save your Windows workspace as a launcher, then bring it back when you need it.**

Reopener inventories open windows, helps preserve supported unsaved work, and creates a portable `.bat` session launcher. Reopen a saved session later without manually finding every app, folder, document, or browser tab.

> Reopener sends normal close requests to captured windows when saving a session. Review the preview and save important work before choosing a mode that closes windows. Use `--save-only` to create a launcher while leaving windows open.

## Features

- Captures visible desktop windows and supports selecting processes with `--only-pids`.
- Reopens Chromium windows with profile, private-browsing mode, and tab URLs for Chrome, Edge, Brave, Vivaldi, and Opera.
- Saves supported unsaved Excel, Word, PowerPoint, Notepad, WordPad, and Paint work before closing; unsaved or read-only documents may be placed in a session-specific `_autosave` folder.
- Captures VS Code, Cursor, Windsurf, and VSCodium workspaces, plus File Explorer folders, Win32 apps, Microsoft Store apps, and URI links.
- Includes a session browser to open, edit, reorder, rename, or delete launchers.
- Generates standalone batch launchers for saved sessions.

Support varies by application and its accessibility, permissions, and save state. Some windows may remain open if an app is busy, elevated, or waiting on a dialog. Reopener reports windows it could not close and non-fatal save warnings.

## Requirements

- Windows 10 or 11
- .NET Framework 4.x C# compiler (`csc.exe`), normally included with Windows
- Desktop applications you want to capture and reopen

The build script prefers the 64-bit .NET Framework compiler and falls back to the 32-bit compiler.

## Quick start

1. Clone or download this repository.
2. Double-click `Reopener.bat`, or run it from Command Prompt or PowerShell.
3. Review the detected windows. Enter a session name to save and close, or type `s` to browse saved sessions.
4. Reopen a generated launcher from the `sessions` folder whenever you want to restore that workspace.

The executable is built automatically on first launch. To build it manually, run `build.bat`.

## Command-line reference

```text
Reopener.bat                     Interactive preview and session creation
Reopener.bat <name>              Save and close using <name>
Reopener.bat --sessions          Browse, open, edit, or delete sessions
Reopener.bat --list              List detected windows without closing them
Reopener.bat --save-only <name>  Create a launcher and leave windows open
Reopener.bat --force             Overwrite an existing session without prompting
Reopener.bat --no-pause          Exit without waiting for a key
Reopener.bat --only-pids 123,456 Limit capture to selected process IDs
Reopener.bat --help              Show command-line help

sessions\<name>.bat --open       Open a session directly
sessions\<name>.bat --legacy     Close current windows, then open the session
sessions\<name>.bat --edit       Edit a session directly
```

## Building from source

Run `build.bat` after changing a file in `src`. It compiles the C# sources into `bin\Reopener.exe` using the .NET Framework compiler and UI Automation, Management, and Web.Extensions assemblies supplied by Windows.

## Session data and privacy

Generated launchers can contain browser URLs, local file and folder paths, executable arguments, and application details. Auto-saved documents may contain personal or confidential information. Keep the `sessions` folder private, inspect generated launchers before sharing them, and do not commit session files or auto-saved documents. These generated files are excluded by `.gitignore` by default.

Reopener operates locally. It does not upload captured windows, URLs, or documents.

## Project layout

```text
src/             C# application source
build.bat        Compile the executable
Reopener.bat     Build on first run, then launch Reopener
sessions/        Generated session launchers and auto-saved work (local only)
bin/             Generated executable (local build output)
```
