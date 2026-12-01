# PPTimeline for Windows · preview

PPTimeline adds a click timeline to desktop PowerPoint. The Windows preview requires desktop PowerPoint for Windows with VBA add-ins enabled and .NET Framework 4.8 or later. Recipients can play the saved presentation in ordinary PowerPoint.

## Install

1. Extract the entire Windows ZIP into a folder. Keep the files together.
2. Open a presentation in desktop PowerPoint and switch to Normal view.
3. Double-click **Install PPTimeline.cmd** in the extracted folder. It copies the companion and add-in to your user profile and registers the add-in with PowerPoint.
4. In PowerPoint, choose **PPTimeline → Open timeline**. You can use the included **Packet delivery.pptx** as a practice slide.

This preview is unsigned. PowerPoint may block downloaded add-ins. If it does, use the file or publisher approval process for your computer. The installer uses your existing Office security settings. [Microsoft’s guide to downloaded Office add-ins](https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked)

## Edit a click

Select **After click 1**. Grab the body of a visible object, move it, and release. The preview follows the pointer. The new position is written to the current click as a native PowerPoint effect. **Start** represents the initial layout. **Master** returns to the ordinary PowerPoint canvas for slide-wide edits such as changing text.

Use **+ State** to append a click. **Animate…** applies an entrance at the selected numbered click. A new On Click emphasis, path or exit inserts the following click and shifts later clicks. The compact scrubber and corner counter also include **+ State**. Effects set to **With Previous** and **After Previous** share a click. **Delete Here** applies an exit. The preferences let you choose a motion path or an instant jump for moves and change the default entrance and exit.

Paste with **Ctrl+V**. If you want to draw a new shape or text box on the slide, choose **Place**, select PowerPoint’s drawing tool, and draw once. Use PowerPoint’s normal Save and Slide Show commands.

If a zoomed or panned view prevents PPTimeline from locating the slide canvas, choose **Fit to Window** in PowerPoint, then select the click again.

## Remove or update

Close the timeline with **×** and leave PowerPoint open. For an update from Cueweave, close its timeline first. The PPTimeline installer migrates the previous registration and keeps your existing preferences. For an update, run **Install PPTimeline.cmd** from the newly extracted package. To remove the Windows companion and its PowerPoint registration, run **Uninstall PPTimeline.cmd** from an extracted package. Presentations retain their native animations.

## Export a reading PDF

Choose **PPTimeline → Export timeline PDF** and pick a filename. If text and objects build up or move through empty space, the PDF uses the final view. When visible content exits, moves off the slide, or another object covers it, the PDF also keeps the last view before the loss. If the last click clears the slide, the export ends on the last visible content. A blank slide still gets one page.

PowerPoint renders a small visibility mask for each object. The exporter checks actual artwork and stacking, so a transparent opening or a translucent highlight can leave the content below it readable. As a rule of thumb, losing about 15% of the visible artwork in a tracked region is enough to keep an earlier page. Text boxes, groups and tables are measured in sections. **With Previous** and **After Previous** effects are evaluated together at their settled click. Hidden slides are included. PowerPoint reports hidden slides and approximations before saving.

## Verify on your Windows desktop

After installing, open desktop PowerPoint and close the timeline palette. In the extracted ZIP, open the **Verification** folder and double-click **Verify Windows.cmd**. It exercises the installed add-in on disposable slides and reports the result. Keep the test presentation in front while it runs. The Windows build also runs independent automated interface checks on GitHub.
