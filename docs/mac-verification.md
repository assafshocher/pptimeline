# Mac drag verification for the 2.7 series

Tested on desktop PowerPoint 16.115.2 and macOS 15.7.4. All slide edits for these checks used disposable presentations.

| Check | Observed result |
| --- | --- |
| Drag a visible object twice in Click 1, with no tool selected | The object followed the pointer on both drags. Screenshots taken with the button held and immediately after release placed its center within two display pixels of the requested point. |
| Inspect PowerPoint during and after the drag | During the gesture the source shape and native effect count stayed fixed. On release the first drag created one path. The second drag updated that path. The raw Master position stayed at (312, 178) slide points. The two final-run checks saw the updated model roughly 0.2 seconds after release, including the time to capture a screenshot. |
| Navigate to Start, back to Click 1, and then Master | The Start and Click 1 screenshots matched their respective positions. Master restored the ordinary PowerPoint canvas. Clicking a projected object selected the correct native shape. Clicking empty space cleared the selection. |
| Save, reopen and play the slide in PowerPoint | The saved shape retained its Master coordinates. Screenshots from the actual Slide Show put the clicked destination within one slide point of its editor position. |
| Paste and draw while a numbered state is open | A picture pasted with ⌘V entered on Click 1. Dragging the pasted picture immediately moved its state endpoint and preserved its native starting coordinates. Drawing and typing in a native Text Box worked both from the recognized Insert ribbon tool and with **Place** followed by the Insert menu. |
| Move an object on its first entrance | The native starting shape stayed in place. Both immediate and delayed entrances appeared at the edited destination. Comparison of the saved timing trees confirmed the same start times for the entrances and their following **After Previous** effects. |
| Edit an existing sequence | Timeline’s Add Animation command and a native effect addition each inserted the next click and shifted the former next click with its attached effects. A configured Fly In entrance appeared at Click 5 without an extra selection step. Delete Here added the configured Zoom exit at Click 6. |
| Exercise the controls and unusual slides | AppKit tests covered the filmstrip, scrubber, corner counter, Master, Close, narrow layouts, overlaps, hidden and view-only objects, busy states, missing object images, rejected moves, and stale refreshes while dragging. A dense synthetic slide contained 140 objects and 41 states. A native regression also covered older slides with separate state copies. |

**Start** edits the initial layout. Choose a numbered **After click** state to edit a later position. When PowerPoint supplies only a flattened image for overlapping artwork, Timeline shows a moving copy and a guide during the drag. PowerPoint supplies the settled frame after release.
