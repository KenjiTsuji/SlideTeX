# Install SlideTeX in PowerPoint

SlideTeX adds a **SlideTeX** button to the **Home** tab. It uses an Office web add-in manifest (.xml). You do not need VBA, a TeX distribution or Ghostscript. The task pane needs an internet connection to its HTTPS host and Microsoft's Office.js service.

## Before you start

**[Download the add-in for Windows and Mac](https://kenjitsuji.github.io/SlideTeX/SlideTeX-Addin.zip)** · [Manifest only](https://kenjitsuji.github.io/SlideTeX/manifest.xml) · [Try it in your browser](https://kenjitsuji.github.io/SlideTeX/)

| Feature                                 | PowerPoint on Windows               | PowerPoint on Mac |
| --------------------------------------- | ----------------------------------- | ----------------- |
| Insert and edit SVG pictures            | Version 2208 or later               | 16.64 or later    |
| Update the same shape                   | Microsoft 365 version 2504 or later | 16.96 or later    |
| Read the exact slide size for centering | Version 2601 or later               | 16.105 or later   |

Availability depends on the Office edition and update channel. SlideTeX requires PowerPointApi 1.5 and either ImageCoercion 1.2 for SVG insertion or PowerPointApi 1.8 for image fills. Older clients without PowerPointApi 1.10 assume 720 × 540 points for new placements. You can move or resize the result.

See Microsoft's [PowerPoint API requirement sets](https://learn.microsoft.com/javascript/api/requirement-sets/powerpoint/powerpoint-api-requirement-sets).

## Personal installation

Use a computer where your organization allows sideloading. Office grants the add-in read and write access to the open presentation. Only register a manifest from a host you trust.

1. Quit PowerPoint. Extract all of [SlideTeX-Addin.zip](https://kenjitsuji.github.io/SlideTeX/SlideTeX-Addin.zip). To build it locally, follow [self-hosting](#self-hosting).
2. Open `Install-Windows.cmd` on Windows or `Install-Mac.command` on Mac. Review the hosting address and the proposed changes. Enter **Y** to register the add-in for your user account.
3. Start PowerPoint. Open **Home → Add-ins** and choose **SlideTeX** if prompted. Once activated, use **Home → SlideTeX** to open the pane.

These optional scripts are unsigned. If a security control prevents a script from running, leave the control in place and use an approved manual method below.

The Windows installer copies the manifest to `%LOCALAPPDATA%\SlideTeX\SlideTeX.xml` and registers its path under `HKCU\Software\Microsoft\Office\16.0\Wef\Developer`. The registry value name is `dd4ac5bd-087b-4bc5-a491-e930106bc6b9`. The Mac installer performs the file copy described below.

### Mac manual setup

1. Quit PowerPoint.
2. In Finder, press **⌘+Shift+G** and go to `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/`.
3. Create a folder named `wef` if it does not exist. Copy `SlideTeX.xml` there. If using the build output, copy `dist/manifest.xml` as `SlideTeX.xml`.
4. Open PowerPoint and choose **Home → Add-ins → SlideTeX**. On some builds, look under **My Add-ins**.

[Microsoft's Mac sideloading guide](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)

### Windows manual setup

1. Put `SlideTeX.xml` or the built `dist/manifest.xml` in a trusted shared folder that only you or your administrator can modify.
2. In PowerPoint, open **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**.
3. Enter the network path to the folder, choose **Add catalog**, enable **Show in Menu** and confirm.
4. Restart PowerPoint. Under **Home → Add-ins → More Add-ins → Shared Folder**, choose **SlideTeX** and select **Add**.

[Microsoft's shared catalog guide](https://learn.microsoft.com/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins)

## Check your installation

For a quick check, open the included [SlideTeX example](https://kenjitsuji.github.io/SlideTeX/SlideTeX-Example.pptx) and select the first equation with the pane open. The source should read `e^{i\pi}+1=0`.

To check insertion, updating and reopening from scratch, follow these steps.

1. Open a blank presentation, choose **Home → SlideTeX** and type `E=mc^2`. Confirm the preview changes as you type.
2. Choose **Insert equation**. Move the equation and resize it in PowerPoint.
3. Select a different shape, then the equation. If the source does not reappear, choose **Reload selection** in the pane.
4. Change the source to `E^2=(pc)^2+(mc^2)^2`, choose **Update equation** and confirm that the center stays in place.
5. Save the .pptx, close it, reopen it and select the equation again. Check that you recover the updated LaTeX, color, size and math style.

Only shapes created by SlideTeX carry its source tags. A pasted PNG or a native PowerPoint equation cannot be loaded this way. Select one shape at a time. If the pane reports a conflict, copy your draft before reloading the saved version.

## Remove or update

For a scripted installation, quit PowerPoint and run `Uninstall-Windows.cmd` or `Uninstall-Mac.command`. For a manual installation, remove the manifest from the Mac folder or the Windows catalog and remove the add-in in PowerPoint. Do not remove shared catalogs that other add-ins use.

Uninstalling leaves existing slides and embedded equations intact. Clear history and remove favorites in the pane first if you want to erase local editor data. A hosted editor update takes effect when the pane reloads. To change the manifest, quit PowerPoint and repeat the original registration steps with the new XML.

## Self-hosting

Use Node.js 22.12 or later. Set the base address to an HTTPS directory ending with a slash.

```sh
npm ci
SLIDETEX_URL=https://your-domain.example/slidetex/ npm run package
```

On Windows PowerShell, set `$env:SLIDETEX_URL = "https://your-domain.example/slidetex/"` and run `npm run package`. The default address is `https://kenjitsuji.github.io/SlideTeX/`.

Deploy the contents of `dist/` at that address. Verify that `taskpane.html`, `commands.html` and the PNG icons are accessible without authentication. Permit the pane to load inside Office. Register the matching `release/SlideTeX.xml` or use `release/SlideTeX-Addin.zip`. The separate `release/SlideTeX.html` is a self-contained offline editor.

For managed devices, ask a Microsoft 365 administrator about [centralized deployment](https://learn.microsoft.com/microsoft-365/admin/manage/centralized-deployment-of-add-ins).
