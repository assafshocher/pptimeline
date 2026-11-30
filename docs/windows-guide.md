# Cueweave for Windows · preview

Cueweave adds a click timeline and named layers to desktop PowerPoint. The Windows preview requires desktop PowerPoint for Windows with VBA add-ins enabled and .NET Framework 4.8 or later. Recipients can play the saved presentation in ordinary PowerPoint.

## Install

1. Extract the entire Windows ZIP into a folder. Keep the files together.
2. Open a presentation in desktop PowerPoint and switch to Normal view.
3. Double-click **Install Cueweave.cmd** in the extracted folder. It copies the companion and add-in to your user profile and registers the add-in with PowerPoint.
4. In PowerPoint, choose **Timeline → Open timeline**. You can use the included **Packet delivery.pptx** as a practice slide.

This preview is unsigned. PowerPoint may block downloaded add-ins. If it does, use the file or publisher approval process for your computer. The installer uses your existing Office security settings. [Microsoft’s guide to downloaded Office add-ins](https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked)

## Edit a click

Select **After click 1**. Grab the body of a visible object, move it, and release. The preview follows the pointer. The new position is written to the current click as a native PowerPoint effect. **Start** represents the initial layout. **Master** returns to the ordinary PowerPoint canvas for slide-wide edits such as changing text.

Use **+ State** to append a click. **Add Animation** inserts the following click and shifts the later clicks. Effects set to **With Previous** and **After Previous** share a click. **Delete Here** applies an exit. The preferences let you choose a motion path or an instant jump for moves and change the default entrance and exit.

Paste with **Ctrl+V**. If you want to draw a new shape or text box on the slide, choose **Place**, select PowerPoint’s drawing tool, and draw once. Use PowerPoint’s normal Save and Slide Show commands.

In Master, select one or more native shapes, choose **Timeline → Assign to layer**, and enter a name. **Browse layers** lets you select and manage those shapes independently.

If a zoomed or panned view prevents Cueweave from locating the slide canvas, choose **Fit to Window** in PowerPoint, then select the click again.

## Remove or update

Close the timeline with **×** and leave PowerPoint open. For an update, run **Install Cueweave.cmd** from the newly extracted package. To remove the Windows companion and its PowerPoint registration, run **Uninstall Cueweave.cmd** from an extracted package. Presentations retain their native animations.

## Verification

The Windows preview includes automated host and interface checks. The repository also provides a native integration test for a Windows computer with desktop PowerPoint. It creates its own test slide, moves an object at a numbered click, and checks the result after reopening the saved presentation.
