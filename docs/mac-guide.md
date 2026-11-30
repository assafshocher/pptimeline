# SlideFlow Timeline 2.7 for PowerPoint on Mac

Open **SlideFlow Timeline.app** in Finder with a presentation open in PowerPoint’s Normal view. The first launch installs the bundled add-in in Office’s Add-Ins folder and loads the Timeline ribbon tab. If macOS asks, allow SlideFlow Timeline to control Microsoft PowerPoint. If PowerPoint prompts about the bundled add-in, enable it. For later sessions, choose **Timeline → Open timeline**, or open the app again.

## Edit at a click

Select **After click 4**, for example. Drag a visible object directly to move it at that click. **Add Animation…** and **Delete Here** also act on objects visible there. A dimmed control means the command is unavailable for the current state or object. **Master** gives you the full PowerPoint editor.

| What you want | How to do it |
| --- | --- |
| Move an object at Click 4 | Grab the body of the object where you see it and drag. Its artwork follows the pointer. Release to save its new position at Click 4. In an overlap, the front visible object takes the drag. |
| Add an object at Click 4 | Use **⌘V** or a PowerPoint command that inserts the object immediately. For a drawing tool, see the placement instructions below. A plain object gets the configured entrance at Click 4. |
| Remove an object from Click 4 onward | Choose **Delete Here**, then click the object if you haven’t already selected it in Timeline. This adds the configured exit at Click 4. **PowerPoint’s own Delete key on a native shape selection removes that shape from the whole slide.** |
| Add an authored animation after Click 4 | Choose **Add Animation…**, pick the object and choose an effect. It becomes the new Click 5. The old Click 5 becomes Click 6 along with its attached effects. Set its speed, path and other options in PowerPoint’s Animation Pane. |
| Edit text, resize, or format a shape across the slide | Choose **Master**. PowerPoint’s native text and formatting tools change the underlying shape. |

Open the **gear** in any palette size to set **Drag**, **Create**, and **Delete** defaults. They start at **Animated Path**, **Appear**, and **Disappear**. **Sudden Teleport** jumps to the destination at the current click. Selecting a different entrance or exit applies that preset to subsequent shortcut edits. These choices apply on this Mac. Saved slides keep their native effects. Shimmer is available as an entrance. At **Start**, a drag sets the original position. On an object’s first entrance, a drag sets where it appears.

## Add something to the slide

The timeline opens in **Master**, PowerPoint’s ordinary slide editor. Use the Insert ribbon or paste with **⌘V** as usual.

To add something on a click, select **After click 1**, for example. Use PowerPoint’s **Insert** menu or **⌘V** immediately. A new picture, shape, table, or text box gets the configured entrance on click 1 and remains visible on later clicks. To make an object visible from the beginning, add it at **Start**. Pasted objects that already have animations keep their timing.

For a tool that needs a click or drag on the slide, choose **Place**, select the tool in PowerPoint, then draw once. In compact or corner view, find **Place PowerPoint Drawing Tool** in the gear menu. When Timeline recognizes the active ribbon Text Box tool, it enables placement automatically. Choose **Place** again to cancel. Pasting and commands that insert immediately need no placement step.

A plain click selects the displayed object for PowerPoint’s ribbon. During text entry the bar shows **PowerPoint edit · Click 1**. Finish typing and click empty space, or select the click again, to resume state dragging. PowerPoint applies native text changes to the source object. A newly pasted or drawn shape without an active text caret returns to the selected state automatically.

## What you see at a state

| On the slide | What appears at Start or after a click |
| --- | --- |
| Whole-object entrance | The object first appears at the state containing its entrance. |
| Whole-object exit | The object disappears at the state containing its exit. An object that only has an exit is visible at Start. |
| Motion or supported emphasis | A visible object takes its settled position or size. For example, Grow/Shrink changes its size around its center. |
| Several effects on one click | The state shows their combined result once the effects finish. An object that enters and then exits on the same click is hidden at that state. |

These rules apply when moving through states in either direction. **Master** gives you the complete editable slide. In a numbered state, drag an object directly at its displayed position. A numbered drag preserves the native starting coordinates, including on the click where the object first enters.

## Add an animation in PowerPoint

Use PowerPoint’s **Animations** tab or **Animation Pane** as usual. **Start** shows the slide before the first presenter click. Each **On Click** effect adds one numbered state. Effects set to **With Previous** or **After Previous** finish within the same click. With Click 2 selected, adding an **On Click** fade to an existing object creates a new Click 3 and shifts the following clicks. A new **With Previous** or **After Previous** effect can join the selected positive click without adding a stop. When a native edit changes several parts of the sequence and its insertion point is ambiguous, the add-in keeps the order shown in PowerPoint’s Animation Pane.

Adding a first entrance to a previously visible object can hide it on earlier clicks, as in PowerPoint playback. The bar updates the click count as effects are added or removed. Selecting a thumbnail renders its current appearance. If you only change the Start setting of an existing effect, PowerPoint can report that edit on the next selection change or Save.

## Try a move

1. Open the included **Packet delivery.pptx** example in PowerPoint. Choose **Timeline → Open timeline**.
2. Click **Start**. The packet is at the sender. Click **After click 1** to see it in transit, then **After click 2** to see it at the receiver.
3. Return to **After click 1** and drag the body of the packet to a new spot. Release the pointer to commit that stop to the current slide. The first and last stops stay in place.
4. Save the presentation normally. Run Slide Show and click twice to play the edited route.

## Controls

- **Master** gives you PowerPoint’s ordinary slide editor for text, formatting, resizing, animations, and selecting objects. Returning to a numbered state picks up your Master edits.
- **+ State** adds a click after the last state, starting with the previous layout. Drag any movable object there to give it a new destination. This also works on an ordinary slide with no animations.
- The **slider icon** switches the filmstrip to a compact scrubber. The **shrink icon** turns it into a corner counter with back and forward arrows. The **film icon** expands it again.
- **×** closes the timeline and returns to regular editing. Edits made by completed drags are already part of the slide. PowerPoint’s normal Save or AutoSave controls persistence to disk.

## Layers

In **Master**, select one or more PowerPoint objects and choose **Timeline → Assign to layer**. Name the layer. The objects remain individually editable. **Browse layers** lists the members and offers selection, visibility, and stacking controls. Layer visibility affects the whole slide, including during playback.

## What this version edits

The timeline shows settled positions before and after presenter clicks. It understands whole-object entrances and exits such as Appear, Fade, Fly In, Wipe, and Zoom. Standard Grow/Shrink effects retain their center and show their settled size. The timeline also supports contiguous straight-line motion paths. On ordinary slides a drag holds the new position until the next authored move. That later destination stays anchored. Older slides built from separate state copies retain their explicit stops. A new path defaults to half a second. Existing path durations are preserved.

Drag the object to change its position at a numbered state. For some effects PowerPoint supplies only a flattened image. In that case a moving copy and guide show the destination during the drag, and the settled frame replaces them on release. PowerPoint’s native formatting tools edit the underlying slide. Select **Master** whenever you want that view with all objects available. When an effect can only be approximated, a notice appears on the affected preview and you can continue scrubbing or moving other objects. PowerPoint keeps the original animation for playback. Slides with object triggers or animations starting automatically on slide entry use Master. Attached connectors and media are view-only in numbered states.

The filmstrip is a Mac palette that follows the PowerPoint window. The slide stays in its original presentation and keeps its native animations. Recipients can play the saved .pptx in PowerPoint without installing SlideFlow.

## Opening the ribbon

Keep the app in a stable folder. If the Timeline tab is missing after first launch, open **Tools → PowerPoint Add-ins** and check **SlideFlowTimeline**. If it is absent, add the included **SlideFlowTimeline.ppam**. Leave it checked and open **SlideFlow Timeline.app** again. If Automation access was declined, enable Microsoft PowerPoint under **System Settings → Privacy & Security → Automation → SlideFlow Timeline** and reopen the app.

This build is for desktop PowerPoint on macOS. It includes Apple silicon and Intel binaries.
