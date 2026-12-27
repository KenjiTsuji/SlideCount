SlideCount  |  Page numbers for PowerPoint

First try the example
---------------------
Open SlideCount-Example.pptx in PowerPoint. Slides 2 and 3 share page 2/4.
Slide 4 is hidden. Slide 7 begins a separate appendix with A1/2.
The numbers remain visible without the add-in.

Personal test installation
--------------------------
Extract all files and quit PowerPoint. Open Install-Windows.cmd on Windows
or Install-Mac.command on macOS. Read the destination and type Y to agree.
If a security control blocks the script, leave it in place. See the manual
setup instructions in the installation guide. Managed devices may require
deployment by an administrator.

Start PowerPoint and choose SlideCount from Home > Add-ins the first time.
Then use Home > SlideCount. Select slide thumbnails, click Group to give
them the same number, and choose the first appendix slide under Settings.
Choose Apply numbers, then save your presentation in PowerPoint.
With automatic updates enabled, keep the pane open while editing.
Reopen it after edits made with the pane closed.

Offline editor
--------------
Open SlideCount.html in your browser, choose Open .pptx and select your file.
Review the page column and choose Save a copy. The original stays intact.
Open the updated copy in SlideCount to edit your rules later.

Access and privacy
------------------
The add-in loads from @PANE_URL@
Office.js loads from Microsoft. The add-in needs an internet connection and
read/write access to the active presentation. Trust the host before installing.
SlideCount processes the slides locally. Settings travel with the presentation.
No local web server is needed for the hosted version.
Windows registers a single value under the current user's Office developer
settings. On Mac the installer copies the manifest to PowerPoint's wef folder.

Remove
------
Quit PowerPoint and run Uninstall-Windows.cmd or Uninstall-Mac.command.
This removes the local registration and leaves your presentations unchanged.
To remove the page numbers use Remove numbers in SlideCount first.

License and manual setup
------------------------
See LICENSE.txt for the MIT License and THIRD-PARTY.txt for bundled licenses.
https://github.com/KenjiTsuji/SlideCount/blob/main/docs/INSTALL.md
