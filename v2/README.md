# Version 2 (in progress)

Version 1 controls PowerPoint through a local HTTP server, which can trip firewalls and needs an admin step to set up. Version 2 uses the browser's native messaging instead, so no port is opened.

| Folder | What is in it |
|---|---|
| `native-host/` | A .NET 8 program that controls PowerPoint |
| `relay-extension/` | A small browser extension that passes messages between the add-in and the program |
| `addin/slideService.ts` | Replaces the file of the same name in the version 1 add-in |

To build the program:

```powershell
cd native-host
dotnet publish -r win-x64 -c Release
```

Then load the extension in Edge, put its ID into `slideService.ts` and the host manifest, and run `install/register-host.ps1`.
