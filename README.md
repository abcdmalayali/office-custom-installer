# Office Custom Installer

**Install Microsoft Office with only the apps you want - or remove Office completely - from one small window.**

It is a friendly front end for Microsoft's own **Office Deployment Tool**: pick the product, channel, language and
apps with dropdowns and tick boxes, and it writes the `configuration.xml` and runs Microsoft's setup for you.
The **Uninstall** tab removes Office with Microsoft's setup and can force-clean what a broken install leaves behind.

![Install tab](screenshot.png)

> Not affiliated with or endorsed by Microsoft. Microsoft, Microsoft 365 and Office are trademarks of Microsoft Corporation.
> This tool does not include Office, Office licences or Microsoft's setup.exe, and it does not activate anything:
> you need your own valid Office licence or Microsoft 365 subscription.

## Download

Get `Office Custom Installer.exe` from the [Releases](../../releases) page and run it (it asks for administrator rights,
like any Office setup). No installation.

Windows may show *"Windows protected your PC"* because the exe is not code-signed: click **More info > Run anyway**,
or run the PowerShell source yourself (see below).

## Microsoft's Office Deployment Tool

The Office Deployment Tool (`setup.exe`) is Microsoft software and is **not included** in this project.
The first time it is needed, the program asks, then:

1. downloads the official Office Deployment Tool package from Microsoft's download page
   ([microsoft.com/download/details.aspx?id=49117](https://www.microsoft.com/en-us/download/details.aspx?id=49117)),
2. checks it carries Microsoft's valid digital signature,
3. opens it so **Microsoft's licence terms are shown and you accept them yourself**, and extracts `setup.exe`,
4. checks `setup.exe`'s signature again and keeps it in `C:\ProgramData\OfficeCustomInstaller\odt\` for next time.

If the download page cannot be read, it offers to download `setup.exe` from Microsoft's Office servers
(`officecdn.microsoft.com`) instead, after asking you to accept Microsoft's licence terms.
You can also choose a `setup.exe` you already have (offline PCs). Files that are not signed by Microsoft are refused.

## Install tab

1. **Office source** - an `.iso` / `.img` file (mounted for you and taken off again afterwards), a folder or drive
   with the Office files, or a download from Microsoft during setup.
2. **Office version** - Microsoft 365 Apps for enterprise / business, Office LTSC 2024 / 2021 (volume) or
   Office 2024 / 2021 retail; update channel, 64 / 32-bit, language. Volume (LTSC) products only work with their
   own channel, so the program picks it for you.
3. **Apps** - Word, Excel, PowerPoint, Access, Outlook, OneNote, Publisher, OneDrive, Teams, ... Everything not ticked is left out.
4. **Options** - remove older MSI Office first, install quietly, close open Office apps.

The right side shows a summary and the exact `configuration.xml`. **Save settings file only** writes it without installing,
and **Open settings file** loads any existing `configuration.xml`.

## Uninstall tab

![Uninstall tab](screenshot-uninstall.png)

It first lists the Office it finds on the PC and shows a **preview of exactly what will be removed**. Tick what to do:

- **Uninstall Office normally** - Microsoft's setup with `<Remove All="TRUE"/>` (Microsoft 365, Office 2019 - 2024)
- **Remove older MSI Office** - `msiexec /x` for Office 2016 / 2013 / 2010 installed the old way
- **Force clean-up of what is left** - in the spirit of Microsoft's OffScrub scripts: closes Office, removes the ClickToRun
  service, Office scheduled tasks, program folders, ClickToRun registry keys, leftover uninstall entries and Office shortcuts
- **Remove Office licences and product keys** (off by default) - product keys installed in Windows, Office KMS server
  settings and the Microsoft 365 sign-in licences of every user. Office has to be activated again afterwards.
- **Remove activator leftovers** (off by default) - deletes scheduled tasks left behind by KMS activator tools

Documents, Excel files, templates (`Normal.dotm`), Outlook data files (`.pst` / `.ost`) and personal Office settings
are never touched. Restart Windows afterwards.

## Files on the PC

- `C:\ProgramData\OfficeCustomInstaller\configuration.xml` - the last install's settings, loaded on the next start
- `C:\ProgramData\OfficeCustomInstaller\odt\setup.exe` - Microsoft's Office Deployment Tool, once downloaded
- `C:\ProgramData\OfficeCustomInstaller\logs\` - Office setup's own logs (button **Office setup logs**)
- `C:\ProgramData\OfficeCustomInstaller\remove-*.log` - what the Uninstall tab did
- `%APPDATA%\OfficeCustomInstaller\settings.json` - light / dark theme

## Privacy

Everything runs on your PC. The only internet access is to Microsoft: the Office Deployment Tool download described
above, and Office itself when you choose to install from Microsoft. Nothing is sent anywhere else.

## Run from source

```powershell
powershell -STA -ExecutionPolicy Bypass -File office-installer.ps1
powershell -STA -ExecutionPolicy Bypass -File office-installer.ps1 -NoInstall                # test mode, runs nothing
powershell -STA -ExecutionPolicy Bypass -File office-installer.ps1 -StartPage Uninstall -NoInstall
```

`-Demo` hides the PC name and product-key ending (for screenshots). Testing the remover without touching Office:
`-TestUninstall -FakeOffice <folder>` works on a fake Office tree in that folder and on registry keys under
`HKCU\Software\OfficeCustomInstaller-RemoveTest`.

Build the exe (uses the C# compiler that ships with Windows; nothing to install):

```powershell
powershell -ExecutionPolicy Bypass -File build\build.ps1
```

## Files

- `office-installer.ps1` - the window (WPF): install, uninstall, Office Deployment Tool download
- `office-remove.ps1` - the removal engine (preview and run), started by the window
- `native.cs` - dark title bar
- `build\` - exe launcher (`Launcher.cs`), manifest, icon and build script

## License

MIT - see [LICENSE](LICENSE). This licence covers this project's own code only, not Microsoft's software.
