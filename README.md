# NextEventClock

An always-on-top Windows utility that displays the current date/time and counts down to your next Outlook calendar event.

## Features

- **Live Clock**: Displays current date and time, updated every second
- **Next Event Countdown**: Shows your next upcoming calendar event with smart time formatting
- **Multi-Calendar Support**: Reads all calendars from all Outlook accounts configured in classic Outlook
- **Smart Time Display**: 
  - Shows countdown (e.g., "in 2:30") when event is within 3 hours
  - Shows time for today's events (e.g., "2:00 PM")
  - Shows full date and time for future events (e.g., "Thu 2:00 PM")
- **Visual Alert**: Background flashes red in the last 60 seconds before an event
- **Dockable**: Choose to dock on the left or right side of the screen
- **Non-Intrusive**: Stays on top but doesn't steal focus or appear in taskbar
- **Lightweight**: Minimal resource usage, updates every 60 seconds

## Screenshots

![NextEventClock Display](./screenshot.png)

## Usage

### Basic Launch

The easiest way to run NextEventClock is to double-click `NextEventClock.vbs`, which will launch the PowerShell script silently in the background.

### Command Line

```powershell
powershell -STA -File NextEventClock.ps1 [-Test] [-Side Left|Right]
```

**Parameters:**
- `-Test` — Display diagnostic info (calendars found and next event details) and exit
- `-Side Left|Right` — Override the saved preference and dock on the specified side

### Context Menu

Right-click the clock to access options:
- **Refresh now** — Force an immediate update from Outlook
- **Dock left** — Move to left side of screen
- **Dock right** — Move to right side of screen
- **Exit** — Close the application

## Configuration

Settings are stored in `settings.json`. Preferences are automatically saved when you change dock position through the context menu.

```json
{"Side":"Left"}
```

## Requirements

- Windows (10 or later recommended)
- Classic Outlook (not Outlook Web or the new Outlook for Windows)
- PowerShell with execution policy that allows scripts
- .NET Framework (included with Windows)

## Technical Details

- **Launcher**: `NextEventClock.vbs` — VBScript wrapper that launches the PowerShell script without a visible console window
- **Main Application**: `NextEventClock.ps1` — PowerShell script that interfaces with Outlook via COM and renders the UI
- **UI Framework**: Windows Forms with native P/Invoke calls for special window styling
- **Calendar Access**: Recursively searches all calendar folders in all Outlook stores

The application uses a mutex to ensure only one instance runs at a time.

## Troubleshooting

### Script won't run
- Ensure PowerShell execution policy allows scripts: `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`
- Or launch with: `powershell -ExecutionPolicy Bypass -File NextEventClock.ps1`

### "Outlook unavailable" message
- Ensure classic Outlook is running
- Check that your Outlook calendars are accessible

### Events not showing
- Run with `-Test` flag to see which calendars were found
- Verify the events aren't marked as "Free" or declined
- Check that events aren't all-day events (those are filtered out)

## License

[Add license info if applicable]
