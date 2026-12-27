# Install SlideCount in PowerPoint

**[Download the ZIP for Windows and Mac](https://kenjitsuji.github.io/SlideCount/SlideCount-Addin.zip)** · [Manifest only](https://kenjitsuji.github.io/SlideCount/manifest.xml) · [Browser editor](https://kenjitsuji.github.io/SlideCount/)

SlideCount adds a **SlideCount** button to the **Home** tab in PowerPoint. It uses a web add-in manifest. The task pane loads over HTTPS and Office.js loads from Microsoft. Install the add-in only if you trust the host and your device allows it to read and write the active presentation.

## Personal installation

1. Quit PowerPoint and extract the entire ZIP.
2. Run `Install-Windows.cmd` on Windows or `Install-Mac.command` on macOS. Review the hosting address and the proposed changes. Type **Y** to register the add-in for your account.
3. Start PowerPoint. Choose **Home → Add-ins → SlideCount** the first time. Some versions list it under **My Add-ins** or **Developer Add-ins**.
4. Click **Home → SlideCount** to open the task pane. Try the included `SlideCount-Example.pptx` before editing your own deck.

The scripts are unsigned and intended for personal sideloading. If a security control prevents a script from running, leave it in place and use an approved manual method. For managed installations, an administrator can use [centralized deployment](https://learn.microsoft.com/microsoft-365/admin/manage/centralized-deployment-of-add-ins).

On Windows the script copies the manifest to `%LOCALAPPDATA%\SlideCount\SlideCount.xml` and registers a single value named `909e9c7f-d872-4751-bd47-c797fad16de0` under `HKCU\Software\Microsoft\Office\16.0\Wef\Developer`. On Mac it copies the manifest into the PowerPoint folder below.

### Manual setup on Mac

1. Quit PowerPoint. In Finder, press **⌘+Shift+G** and open `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/`.
2. Create a folder named `wef` if needed. Copy `SlideCount.xml` there.
3. Open PowerPoint and choose **Home → Add-ins → SlideCount**.

[Microsoft's instructions for Mac](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)

### Manual setup on Windows

1. Place `SlideCount.xml` in a trusted network folder that only you or an administrator can modify.
2. In PowerPoint, open **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**.
3. Enter the network path to the folder, click **Add catalog**, select **Show in Menu** and confirm.
4. Restart PowerPoint. In **Home → Add-ins → More Add-ins → Shared Folder**, select **SlideCount** and click **Add**.

[Microsoft's instructions for shared catalogs](https://learn.microsoft.com/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins)

## Task pane

The **Slides** tab shows the numbers that will be applied. The **Settings** tab highlights the number position and shows the slide title for reference. These images show the actual pane running with sample data in an Office.js test environment.

| Slides                                                        | Settings                                                                   |
| ------------------------------------------------------------- | -------------------------------------------------------------------------- |
| ![Two slides selected and grouped on page 2 of 4](slides.png) | ![Appendix starts at slide 7 with automatic updates enabled](settings.png) |

## Check the installation

1. Open a copy of [the example](../public/SlideCount-Example.pptx). Open **Home → SlideCount**. The pane should list eight slides, four main pages and two appendix pages.
2. Select slides 2 and 3 in PowerPoint's thumbnail view. If the checkboxes do not follow, click **Use selection** or check them in SlideCount. Click **Ungroup**. Both the page column and the total should change. Click **Undo** to restore the group.
3. In **Settings**, change **Appendix starts at** from slide 7 to slide 8. Check that slide 7 becomes 5/5 and slide 8 becomes A1/1. Click **Update numbers**.
4. Return the appendix to slide 7 and click **Update numbers**. With **Update automatically** on, unhide slide 4 in PowerPoint. Leave the pane open and check that slide 4 receives 3/5 and the appendix still starts at A1/2.
5. Hide slide 4 again. Insert a slide before the appendix. Check that the appendix stays attached to the same slide. Save, close, reopen and check that the rules are still present.
6. Select **Remove numbers** on the test copy. Check that your other text boxes and slide content remain in place.

## Compatibility and limits

- Use an up-to-date desktop build of PowerPoint on Windows or macOS. The manifest requests [PowerPointApi 1.5](https://learn.microsoft.com/javascript/api/requirement-sets/powerpoint/powerpoint-api-requirement-sets). The host must also support [reading the compressed presentation](https://learn.microsoft.com/office/dev/add-ins/develop/get-the-whole-document-from-an-add-in-for-powerpoint-or-word).
- SlideCount takes a local snapshot to read slide order, dimensions, hidden flags and saved rules. The pane accepts snapshots up to 256 MB. Checks are spaced about 12 seconds apart for small decks, 30 seconds for files of at least 16 MB and 60 seconds for files of at least 64 MB. To avoid periodic reads, turn off **Update automatically** and apply the setting.
- Automatic updates start after you first apply the numbers. Save changes in PowerPoint. The pane pauses automatic writes in slide show view, when edits are pending or if the appendix start disappears. Closing the pane leaves static text on the slides.
- If the slide order changes while you edit rules, reload the presentation before applying again. Reloading discards uncommitted rules. If an update cannot be verified, inspect the presentation and reload before saving.
- PowerPoint's own slide number placeholders and ordinary text boxes are left alone. If you see two numbers, turn off the built-in field under **Insert → Slide Number**. Keep each SlideCount text box separate from PowerPoint shape groups.
- The browser editor supports ordinary `.pptx` files up to 64 MB, with a 160 MB limit on expanded package data. Password-protected, signed, macro-enabled and unsupported files are rejected. The browser writes a new copy.
- Settings and group identifiers are PowerPoint tags. Saving through an editor that removes tags can break later updates. PDF exports retain only the visible numbers.

## Update or uninstall

Hosted application updates load when you reopen the pane. If the manifest changes, quit PowerPoint and repeat installation with the new version.

For a scripted installation, quit PowerPoint and run `Uninstall-Windows.cmd` or `Uninstall-Mac.command`. For a manual installation, remove only the SlideCount manifest and the corresponding add-in. Leave shared catalogs used by other add-ins in place.

Uninstalling leaves presentations unchanged. To remove numbers, use **Remove numbers** and save the presentation before uninstalling.

## Hosting

The default address is `https://kenjitsuji.github.io/SlideCount/`. For another host, provide an HTTPS directory URL ending in a slash. Use Node.js 22.12 or later.

```sh
npm ci
SLIDECOUNT_URL=https://example.org/slidecount/ npm run package
```

For PowerShell, set `$env:SLIDECOUNT_URL = "https://example.org/slidecount/"` and run `npm run package`. Publish the contents of `dist/` at that URL. For GitHub Pages, serve those files from the root of the `gh-pages` branch. Verify the task pane, command page, manifest, icons, installer and example are publicly readable over HTTPS. Permit the host to load inside Office. Install the matching `release/SlideCount.xml` or `release/SlideCount-Addin.zip`.
