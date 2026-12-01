# Mac interaction verification

## Checks in 2.8.0

In desktop PowerPoint a ten-slide fixture produced 15 PDF pages. Text extraction and pixel checks verified the selected builds in order. Adding a label and moving a box across empty space produced one page. A moving card preserved the last view with the label exposed. An exit, an opaque half-cover, and a shape moving off the slide each preserved an earlier view. A ring around a marker, a translucent highlight, and deleting a shape already hidden behind a card produced no extra pages. A slide that cleared at the last click ended on its visible text, and a completely blank source slide retained one page.

## Checks in 2.7.5

In desktop PowerPoint, the previous build failed to open **After click 2** on a slide with 22 top-level objects whose native stacking positions ranged up to 48. The updated build rendered all 18 states on that slide and all 142 states across a 34-slide test presentation. Starting with keyboard focus in the thumbnail pane, the grouped-slide regression opened the slide canvas and matched every visible object in every state to its original PowerPoint shape ID. Exporting the same grouped slide produced an 18-page PDF with distinct Start and After click 2 pages.

## Checks in 2.7.4

Clicking the normal **Blinds** entrance in the installed Animations ribbon replaced a text box’s automatic Appear at Click 2. The deck retained three clicks. Delete still offered the state scope after using the ribbon. The **+** button in the corner counter appended Click 4. The native animation regression also covered replacing an automatic Appear at the active click, preserving the existing click anchor and its After Previous tail, adding another entrance without shifting later clicks, inserting a new On Click emphasis, and adding the first entrance from Start.

Using the installed **PPTimeline → Export timeline PDF** command on a three-slide PowerPoint fixture produced five PDF pages. The Save panel suggested the presentation folder and the export identified one hidden slide before writing the PDF. A text extractor verified the static slide, each entrance and exit, and the hidden final slide. The original slide numbers read **7, 8, 8, 8, 9**, including the inline field on each build of slide 8. Pixel checks placed a green packet at its start on pages 2 and 3 and at its motion-path endpoint on page 4. The source kept its slide and effect counts, base position, hidden flag, and saved status.

## Checks in 2.7.3

On a disposable three-click slide, an oval covered a fixed patch of the slide in Master and left it white at Click 1. Screen sampling started before each gesture and continued through release and the subsequent redraw.

| Interaction at Click 1 | Observed in PowerPoint |
| --- | --- |
| Drag the oval | The patch stayed white in all 253 samples. The numbered state gained the requested endpoint. A separate drag left the native starting coordinates and Master thumbnail pixels intact. Dragging in **Start** updated both. |
| Draw a rectangle | With the previous build the Master oval appeared in 94 of 250 samples. With 2.7.3 the patch stayed white in all 254 samples and the native shape count increased by one. |
| Draw a text box and type | The previous build showed the Master oval in 146 of 252 samples. In the installed 2.7.3 build the patch stayed white in all 252 samples. A separate on-screen check confirmed that the typed text **Signal 837** was visible during editing and that the native text box contained those characters. |
| Paste formatted text | PowerPoint created a native text box and the patch stayed white in all 251 samples. |

With macOS Accessibility access off, physical Backspace and Forward Delete opened the scope menu for a selected object. **Cancel** kept it selected. **Only this state** removed it at Click 2 and restored it at Click 3. **This and following states** removed it at Clicks 2 and 3. At the last visible click, Delete applied immediately. All eight source shapes remained in PowerPoint. After dragging the oval at Click 2, pressing Delete immediately opened the chooser for the moved oval. With an active text caret, Backspace changed **abcd** to **abc**.

## PowerPoint checks from the 2.7 series

Tested on desktop PowerPoint 16.115.2 and macOS 15.7.4. All slide edits for these checks used disposable presentations.

| Check | Observed result |
| --- | --- |
| Drag a visible object twice in Click 1, with no tool selected | The object followed the pointer on both drags. Screenshots taken with the button held and immediately after release placed its center within two display pixels of the requested point. |
| Inspect PowerPoint during and after the drag | During the gesture the source shape and native effect count stayed fixed. On release the first drag created one path. The second drag updated that path. The raw Master position stayed at (312, 178) slide points. The two final-run checks saw the updated model roughly 0.2 seconds after release, including the time to capture a screenshot. |
| Navigate to Start, back to Click 1, and then Master | The Start and Click 1 screenshots matched their respective positions. Master restored the ordinary PowerPoint canvas. Clicking a projected object selected the correct native shape. Clicking empty space cleared the selection. |
| Save, reopen and play the slide in PowerPoint | The saved shape retained its Master coordinates. Screenshots from the actual Slide Show put the clicked destination within one slide point of its editor position. |
| Paste and draw while a numbered state is open | A picture pasted with ⌘V entered on Click 1. Dragging the pasted picture immediately moved its state endpoint and preserved its native starting coordinates. Drawing and typing in a native Text Box worked from the recognized Insert ribbon tool and after manually arming the next drawing gesture through the palette. |
| Move an object on its first entrance | The native starting shape stayed in place. Both immediate and delayed entrances appeared at the edited destination. Comparison of the saved timing trees confirmed the same start times for the entrances and their following **After Previous** effects. |
| Edit an existing sequence | Timeline’s Add Animation command and a native effect addition each inserted the next click and shifted the former next click with its attached effects. A configured Fly In entrance appeared at Click 5 without an extra selection step. Delete Here added the configured Zoom exit at Click 6. |
| Exercise the controls and unusual slides | AppKit tests covered the filmstrip, scrubber, corner counter, Master, Close, narrow layouts, overlaps, hidden and view-only objects, busy states, missing object images, rejected moves, and stale refreshes while dragging. A dense synthetic slide contained 140 objects and 41 states. A native regression also covered older slides with separate state copies. |

**Start** edits the initial layout. Choose a numbered **After click** state to edit a later position. When PowerPoint supplies only a flattened image for overlapping artwork, Timeline shows a moving copy and a guide during the drag. PowerPoint supplies the settled frame after release.

## Checks in 2.7.2

| Check | Observed result |
| --- | --- |
| Drag an object with PowerPoint’s Change Fill Color animation | Dragging at an earlier click and at the color-change click reached both requested endpoints. The original shape kept its Master position and its native color effect. On a copy of a three-click slide, a pointer drag at Click 1 moved the oval 89 slide points left and 67 points up. Inspection of the saved .pptx confirmed that the native starting transform and color target stayed the same and its existing motion path changed. |
| Create a rectangle at a numbered click | Pasting a text box and drawing a rectangle at Click 2 produced two new native Appear effects. Both objects appeared in the Click 2 and Click 3 previews and were absent at Start and Click 1. |
| Choose a drawing tool directly in PowerPoint | Clicking **Insert → Shape → Rectangle** turned **Draw** on within about a quarter second in this run. Dragging on the slide created a native rectangle at Click 3. Choosing **Insert → Text Box**, drawing and typing at Click 1 created a native text box. Escape returned the canvas to state dragging. The new text appeared on clicks 1–3 and was absent at Start. |

A native three-click regression tested local deletion with and without a later authored entrance, continuing deletion across a later entrance, and managed slides with separate state copies. Both scope choices preserved the number of presenter clicks. A second regression checked that a shortcut move followed by a same-state exit dropped the new path and restored the start of a later authored path. An explicitly authored After Previous path retained its original timing.

On a disposable eight-shape slide in the installed 2.7.2 build, six cached click changes took 129–264 ms from the start of an automated press until the new native watch and visible canvas both matched. Three drag endpoints settled 445–476 ms after the gesture driver returned. The object followed the pointer while held. The filmstrip accepted five rapid click choices and finished on the last one. These are timings for that slide on this Mac.

Both scope choices also ran from the installed right-click menu. A text box removed only at Click 1 returned at Click 2. The continuing choice kept a rectangle absent at Click 2 and Click 3. With Accessibility off for the installed helper, a direct projected selection left PowerPoint focused on the slide pane with no native shape selected. A bare Backspace preserved both slides and all eight shapes, even after starting in the thumbnail pane. A separate permission-enabled QA process used the release keyboard handler with PowerPoint as its target. It consumed a Backspace once, requested the scope chooser once, and preserved the selected native shape.

The local drawing-tool tests checked that a busy preview defers a native tool query, a stale state or input discards it, and an idle preview issues no new query. Accessibility fixtures cover Insert-menu shapes and ribbon galleries, including rejection of formatting commands and multi-click curves. The [Mac build instructions](../BUILD-mac.md) give the command to reproduce these checks.
