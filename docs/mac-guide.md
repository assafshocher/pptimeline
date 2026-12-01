# PPTimeline 2.8.0 for PowerPoint on Mac

Open **PPTimeline.app** in Finder with a presentation open in PowerPoint’s Normal view. The first launch installs the bundled add-in in Office’s Add-Ins folder and loads the PPTimeline ribbon tab. If macOS asks, allow PPTimeline to control Microsoft PowerPoint. macOS can also ask to let PPTimeline access data from other apps when it opens PowerPoint’s temporary folder for state previews. If PowerPoint prompts about the bundled add-in, enable it. For later sessions, choose **PPTimeline → Open timeline**, or open the app again.

## Edit at a click

Select **After click 4**, for example. Drag a visible object directly to move it at that click. Use PowerPoint’s **Animations** tab to add an effect. To remove an object at a click, select it in the state canvas and press **Delete**, or right-click it and choose **Delete Here**. A dimmed control means the command is unavailable for the current state or object. **Master** gives you the full PowerPoint editor.

| What you want | How to do it |
| --- | --- |
| Move an object at Click 4 | Grab the body of the object where you see it and drag. Its artwork follows the pointer. Release to save its new position at Click 4. In an overlap, the front visible object takes the drag. |
| Add an object at Click 4 | Paste with **⌘V**, use an Insert command, or choose a shape or text box and draw it on the slide. A plain object gets the configured entrance at Click 4. |
| Remove an object at Click 4 | Click the object in the state canvas and press **Delete**, or right-click it and choose **Delete Here**. If the box also appears later, choose **Only this state** to restore it at the next click where it was visible, or **This and following states** to keep it absent. The earlier clicks keep the object. |
| Choose an entrance at Click 4 | Click the object, then choose the entrance in PowerPoint’s **Animations** ribbon. An existing automatic Appear at Click 4 becomes the chosen entrance. The click count stays the same. |
| Add an emphasis, path, or exit after Click 4 | Choose an **On Click** effect in PowerPoint’s **Animations** ribbon or use **gear → Add Animation…**. The new Click 5 shifts the former Click 5 forward. Adjust the speed and timing in the Animation Pane. |
| Edit text, resize, or format a shape across the slide | Choose **Master**. PowerPoint’s native text and formatting tools change the underlying shape. |

Open the **gear** in any palette size to set **Drag**, **Create**, and **Delete** defaults. They start at **Animated Motion Path**, **Appear**, and **Disappear**. **Sudden Teleport** jumps to the destination at the current click. Selecting a different entrance or exit applies that preset to subsequent shortcut edits. These choices apply on this Mac. Saved slides keep their native effects. Shimmer is available as an entrance. At **Start**, a drag sets the original position. On an object’s first entrance, a drag sets where it appears.

Click a movable object in the numbered state, then press **Delete** (Backspace or Forward Delete). This works with the standard macOS permissions. If the object appears in a later state, choose the scope or **Cancel**. If this is the last state where it appears, the exit applies immediately. Inside a text box, Delete edits text. In **Master**, PowerPoint handles deletion normally. To select the native source object explicitly, use **right-click → Select in PowerPoint**.

Move and then delete an object at the same click and the shortcut-created move is folded into the exit. Use two states to show a move before deletion, or use **After Previous** in the Animation Pane. PPTimeline can recover moves it has tracked during editing on the current ordinary slide. It preserves a path that was retimed in PowerPoint or whose editing history is unavailable after reopening the deck.

## Add something to the slide

The timeline opens in **Master**, PowerPoint’s ordinary slide editor. Use the Insert ribbon or paste with **⌘V** as usual.

To add something on a click, select **After click 1**, for example. Use PowerPoint’s **Insert** menu or **⌘V** immediately. A new picture, shape, table, or text box gets the configured entrance on click 1 and remains visible on later clicks. To make an object visible from the beginning, add it at **Start**. Pasted objects that already have animations keep their timing.

For a rectangle, choose **Insert → Shape → Rectangle** in PowerPoint’s menu bar, then drag on the slide. You can also choose **Text Box** or a shape from the ribbon. For common shapes and text boxes, PPTimeline asks PowerPoint which drawing tool is selected and lets that tool take the next slide gesture. On Macs with Accessibility access it can also recognize selections from an accessible shape gallery. The state stays visible while you draw. An outline follows the pointer until PowerPoint places the shape. When you type in a text box, a small opening around the native text lets you see the characters and caret. For existing text that has moved, the opening follows the source text box in PowerPoint.

If the preview still intercepts a drawing tool, choose **gear → Draw with PowerPoint’s Insert Tool**, then draw once with the selected tool. This fallback is available in every palette size. Press **Esc** to cancel. For shapes that need several clicks, such as a freeform outline, draw in **Master**.

A plain click selects the displayed object for PowerPoint’s Animations ribbon. During text entry the bar shows **PowerPoint edit · Click 1**. Finish typing and press **Esc** to leave the text box and resume state dragging. You can also click empty space or select the same timeline state again. PowerPoint applies native text changes to the source object. A newly pasted or drawn shape without an active text caret returns to the selected state automatically.

## What you see at a state

| On the slide | What appears at Start or after a click |
| --- | --- |
| Whole-object entrance | The object first appears at the state containing its entrance. |
| Whole-object exit | The object disappears at the state containing its exit. An object that only has an exit is visible at Start. |
| Motion or supported emphasis | A visible object takes its settled position or size. For example, Grow/Shrink changes its size around its center. |
| Native effect that only changes color | The preview can show the original fill, line or text color. An otherwise movable object stays draggable at the displayed position. Slide Show plays the original color effect. |
| Several effects on one click | The state shows their combined result once the effects finish. An object that enters and then exits on the same click is hidden at that state. |

These rules apply when moving through states in either direction. **Master** gives you the complete editable slide. In a numbered state, drag an object directly at its displayed position. A numbered drag preserves the native starting coordinates, including on the click where the object first enters.

## Add an animation in PowerPoint

Use PowerPoint’s **Animations** tab or **Animation Pane** as usual. **Start** shows the slide before the first presenter click. Each **On Click** effect adds one numbered state. Effects set to **With Previous** or **After Previous** finish within the same click. With Click 2 selected, a new entrance runs on Click 2. Choosing an entrance at **Start** uses Click 1. Adding a new **On Click** emphasis, path, or exit creates Click 3 and shifts the following clicks. A new **With Previous** or **After Previous** effect can join the selected positive click without adding a stop. When a native edit changes several parts of the sequence and its insertion point is ambiguous, the add-in keeps the order shown in PowerPoint’s Animation Pane.

Adding a first entrance to a previously visible object can hide it on earlier clicks, as in PowerPoint playback. The bar updates the click count as effects are added or removed. Selecting a thumbnail renders its current appearance. If you only change the Start setting of an existing effect, PowerPoint can report that edit on the next selection change or Save.

## Try a move

1. Open the included **Packet delivery.pptx** example in PowerPoint. Choose **PPTimeline → Open timeline**.
2. Click **Start**. The packet is at the sender. Click **After click 1** to see it in transit, then **After click 2** to see it at the receiver.
3. Return to **After click 1** and drag the body of the packet to a new spot. Release the pointer to commit that stop to the current slide. The first and last stops stay in place.
4. Save the presentation normally. Run Slide Show and click twice to play the edited route.

## Export a reading PDF

Choose **PPTimeline → Export timeline PDF** and pick a filename. If text and objects build up or move through empty space, the PDF uses the final view. When visible content exits, moves off the slide, or another object covers it, the PDF also keeps the last view before the loss. If the last click clears the slide, the export ends on the last visible content. A blank slide still gets one page.

PowerPoint renders a small visibility mask for each object. The exporter checks actual artwork and stacking, so a transparent opening or a translucent highlight can leave the content below it readable. As a rule of thumb, losing about 15% of the visible artwork in a tracked region is enough to keep an earlier page. Text boxes, groups and tables are measured in sections. **With Previous** and **After Previous** effects are evaluated together at their settled click.

The export uses the open presentation, including unsaved edits. Ordinary text stays selectable and the original slide numbers repeat across that slide’s pages. The export includes hidden slides and tells you before saving if it found any. It also identifies slides where object-triggered branches or effects outside the timeline preview need review. You can cancel before publishing the PDF.

## Controls

- **Master** gives you PowerPoint’s ordinary slide editor for text, formatting, resizing, animations, and selecting objects. Returning to a numbered state picks up your Master edits.
- **+ State** is available in the filmstrip, scrubber and corner counter. It adds a click after the last state, starting with the previous layout. Drag any movable object there to give it a new destination. This also works on an ordinary slide with no animations.
- The **slider icon** switches the filmstrip to a compact scrubber. The **shrink icon** turns it into a corner counter with back and forward arrows. The **film icon** expands it again.
- **×** closes the timeline and returns to regular editing. Edits made by completed drags are already part of the slide. PowerPoint’s normal Save or AutoSave controls persistence to disk.

## What this version edits

The timeline shows settled positions before and after presenter clicks. It understands whole-object entrances and exits such as Appear, Fade, Fly In, Wipe, and Zoom. Standard Grow/Shrink effects retain their center and show their settled size. The timeline also supports contiguous straight-line motion paths. On ordinary slides a drag holds the new position until the next authored move. That later destination stays anchored. Older slides built from separate state copies retain their explicit stops. A new path defaults to half a second. Existing path durations are preserved.

Drag the object to change its position at a numbered state. For some effects PowerPoint supplies only a flattened image. In that case a moving copy and guide show the destination during the drag, and the settled frame replaces them on release. PowerPoint’s native formatting tools edit the underlying slide. Select **Master** whenever you want that view with all objects available. When an effect can only be approximated, a notice appears on the affected preview and you can continue scrubbing or moving other objects. PowerPoint keeps the original animation for playback. Slides with object triggers or animations starting automatically on slide entry use Master. Attached connectors and media are view-only in numbered states.

The filmstrip is a Mac palette that follows the PowerPoint window. The slide stays in its original presentation and keeps its native animations. Recipients can play the saved .pptx in PowerPoint without installing PPTimeline.

## Opening the ribbon

Keep the app in a stable folder. If the PPTimeline tab is missing after first launch, open **Tools → PowerPoint Add-ins** and check **SlideFlowTimeline**. If it is absent, add the included **SlideFlowTimeline.ppam**. Leave it checked and open **PPTimeline.app** again. If Automation access was declined, enable Microsoft PowerPoint under **System Settings → Privacy & Security → Automation → PPTimeline** and reopen the app.

This build is for desktop PowerPoint on macOS. It includes Apple silicon and Intel binaries.
