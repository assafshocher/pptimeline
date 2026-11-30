# PPTimeline behavior spec

**Proposed design for the desktop PowerPoint add-in.** The last section describes the installed 2.7 build. The examples below are acceptance criteria for future builds.

## The goal

**What I see at a selected click should be what my audience sees when that click finishes.** I can edit that result directly, choose how the transition plays, and deliver an ordinary PowerPoint presentation that reproduces both. The editor should make an operation available at a click only when it can honor that promise.

A **state** records the settled properties of the slide’s logical objects, including the position and content of objects currently hidden. A **transition** holds the ordered or overlapping effects that take the slide from one state to the next. Think of **Click 1 → transition for Click 2 → Click 2**. For supported, finite sequences, two rules connect editing with playback.

- **Playback to editor.** Play the incoming transition from the preceding state. Its settled properties determine the state shown when scrubbing.
- **Editor to playback.** Edit a state. Update the incoming transition so that, played from the preceding state, it reaches the edited result. Preserve other authored behavior and all earlier states. Opening, scrubbing or selecting alone leaves the native sequence intact.

There is no unique animation between two states. A jump, a straight move and an arc can share endpoints. A pulse, a full rotation or a sound cue may leave identical pictures at both ends. Preserve the authored transition even when its visual change at rest is zero. A slide with branching interactions or ongoing playback can have several possible outcomes at the same click number. Only the deterministic parts can be represented by a single settled state.

## Two ways to author the same click

| Intent while viewing After click 2 | What Timeline does |
| --- | --- |
| **Edit the result.** Drag a box from A to B, or resize it from 100 to 150 points wide. | Set the destination at Click 2. Adjust a compatible existing move or resize while preserving its timing and the author’s path choices where possible. For a new transition, use the defaults below. |
| **Change how it gets there.** Choose an arc, a two-second duration, easing, or an instant jump for the existing move. | Edit that move. Keeping the destination at B keeps the later settled position at B. Dragging the end of the path to C explicitly changes the destination to C. |
| **Add Animation.** Choose a new effect while viewing Click 2. | Insert a new Click 3 for the effect and select it. Move the former Click 3, including its automatic effects, to Click 4. To deliberately combine an effect with an existing click, use With Previous or After Previous in PowerPoint. |
| **Request another presenter click.** Choose New Click after Click 2. | Insert a transition and a stop after Click 2. The old Click 3 becomes Click 4 and keeps its authored effects. |

Direct edits describe a single result for each object at the selected click. For example, move a box three times while editing Click 2 and its final position is the last place you put it. Move the box and then delete it while still editing Click 2 and it exits as if you had simply deleted it there. To show the move first, put the move at Click 2 and the exit at Click 3. To show both on one presenter click, explicitly author the move and set the exit to **After Previous**. A shortcut should preserve timing the author explicitly set in the Animation Pane.

A shortcut edit writes to the current click. Adding an entrance at a numbered click places it on that click. Adding a new On Click emphasis, path or exit creates the following click. With Previous and After Previous anchor the new effect to the chosen effect within that click. At Start, offer On entry or the first presenter click as destinations for an animation. Direct edits at Start set initial values. Edits made explicitly in PowerPoint’s Animation Pane follow the native order and triggers the author chose. An explicit effect uses native playback semantics. In particular, an object’s first entrance can make it absent on earlier clicks. Adjusting the path, retiming an existing move and deliberately adding a second move have distinct outcomes.

## How an edit becomes PowerPoint playback

For one completed gesture, identify the logical object, the properties the author changed, the prior state, the desired result and any explicitly chosen transition. Use the following questions in order. The decision applies to **this edit on this object with its current dependencies**. “Text box” alone cannot determine eligibility.

1. **Can native effects on the same object reproduce the change?** Prefer retargeting an existing compatible effect. Otherwise compose native effects at the same click. A resize about a particular corner, for example, may need both scale and translation. Preserve authored timing, path, transient effects and unrelated properties. If the chosen motion cannot be preserved, let the author explicitly change it.
2. **Can two editable versions reproduce the change?** A discrete change can use one logical object with two native versions. Keep the earlier version for the earlier clicks. At the selected instant, hide it and reveal the edited version on the same click. Use the smallest independently replaceable object. A plain label changing from “Draft” to “Approved” is a candidate. Keep later motion, visibility, stacking, reading order, links, triggers and connector attachments working where applicable. If the author requested a gradual transformation, an abrupt swap fails the test.
3. **If neither works, what scope is honest?** Keep a slide-wide change such as changing the slide layout in Master. Keep an existing native interaction playable and identify any affected state editing that is unavailable. If a change makes sense only at one click and cannot be encoded faithfully, explain the limitation before touching the slide. Selection, zoom and scrubbing are editor actions and never enter this translation process.

A replacement qualifies when the saved deck plays the intended transition, remains editable, and preserves the behavior of everything that refers to the object. For example, a label that is also the target of a click trigger has an additional dependency to preserve. These tests cover new edit types without introducing a separate policy for every ribbon command. PowerPoint documents native targets for position, dimensions, rotation, fill and several text styles. Its property list has no target for replacing the words of a label. [PowerPoint animation properties](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.msoanimproperty)

## What counts as a state

| State | What the editor shows |
| --- | --- |
| **Master** | PowerPoint’s full authoring view. Use it for the underlying shape and slide-wide corrections. It sits outside playback and the click count. |
| **Start** | The slide at entry, before any animation plays. A shape waiting for its entrance is absent. |
| **On entry** | If a finite automatic sequence runs before the first click, show its settled result as an unnumbered stop. A slide without such a sequence goes straight from Start to Click 1. |
| **After click N** | The result after presenter click N and the finite effects it starts have finished. Scrubbing forward, backward, or directly to N gives the same picture. |

Each **On Click** in the main presenter sequence gets a numbered stop, even if its picture matches the preceding one. **With Previous** and **After Previous** belong to the sequence already running. Duration and delay affect playback within that sequence. For preview, assume the presenter lets the sequence finish before advancing. These rules follow PowerPoint’s trigger and rewind settings. [Microsoft’s animation timing reference](https://support.microsoft.com/en-us/powerpoint/set-the-start-time-and-speed-of-an-animation-effect)

## What each effect leaves on the slide

| Effect | Settled result |
| --- | --- |
| Entrance or exit | An entrance makes the object visible. An exit hides it until a later entrance. A shape whose only visibility effect is an exit starts visible. An entrance followed by an exit on one click can be visible during playback and absent at the stop. |
| Persistent emphasis or motion | Retain the property PowerPoint retains. A held fill change ends at the new color. Grow to 150% ends at the resulting size. A motion path ends at its destination. Other properties carry forward. |
| Transient emphasis | A pulse that returns to its starting size leaves that size at the stop. A full spin can end at the same orientation. Their presenter clicks still appear on the timeline. |
| Rewind, repeat or after-effect | Evaluate the actual settings, including a finite repeat, reversal, rewind, dim, or hide. A change scheduled for the next click takes effect on that next click. |
| Several effects in one click | Combine their results in native playback order and timing. For example, a returning pulse followed by a held fill change leaves the original size and the new fill. |

The yellow icon identifies the **emphasis** category. To draw a frame, the editor needs the effect’s target property, timing and end behavior. Visibility is a separate property. For example, a red fill may persist while its object is hidden and become visible when the object re-enters. Paragraph builds apply to the targeted paragraph.

For an endless pulse, an object-triggered branch, a media cue, or overlapping effects whose result the add-in cannot determine, identify the affected object and property. Offer PowerPoint playback for that case. Keep independently known properties and clicks available where their results can be established. Object and media triggers depend on actions outside the numbered presenter sequence. [Microsoft’s trigger reference](https://support.microsoft.com/en-us/powerpoint/trigger-an-animation-effect)

## What an edit means

**Master** edits the underlying shape. A typo correction there reaches all states that inherit that text. **Start** edits an initial property value. **After click N** sets the chosen property at N. An edit at **On entry** belongs to the automatic entry sequence and consumes zero presenter clicks. Earlier states keep their values. Later states inherit the edit until another instruction changes that property. A click that only affects another object or property imposes no new value.

A later absolute destination stays anchored. A later relative effect keeps its meaning. For example, if you set a width to 100 points at Click 2 and Click 4 says “grow to 150%,” the width at Click 4 becomes 150 points. If Click 4 explicitly sets a width of 120 points, it still ends at 120. Removing a property change restores inheritance from the preceding state.

| Action at a numbered state | Proposed result in Slide Show |
| --- | --- |
| Drag a visible object | Set its position at this click. Retarget its existing compatible motion path. If it has none, create a straight move. Dragging an object at its first entrance places its entrance at that destination. |
| Resize or rotate | Set the size or angle at this click. A resize preserves the anchor used by the gesture, such as the opposite corner. A Grow/Shrink effect played from the center preserves its center. |
| Change a solid fill, outline color, or whole-object text color | Set that particular color at this click. Other colors and text styling carry forward independently. |
| Type different text | Replace the wording at this click, in one step. “Draft” through Click 1 can become “Approved” from Click 2 onward. Commit the completed text edit as one change. Earlier wording, later explicit replacements and the object’s existing motion are preserved. |
| Insert or paste a plain object | It first appears on this click and persists until an exit. Inserting at Start makes it initially present. Inserting in Master creates an ordinary PowerPoint object. A pasted object with its own effects keeps their native timing by default. Show its actual first appearance in the timeline so the author can retime it explicitly. |
| Hide, show or delete | Delete on a selected object removes it at Click N. If the choice affects later states, ask whether to hide it at this state only or at this and all following states. Keep earlier visibility unchanged. Delete while typing edits characters. Removing the object from the entire slide is a Master operation. The object list can address an absent object for a later Show. |
| Select, place a caret, scrub, or switch palette size | These interactions only change the editor. On the slide canvas, hit testing follows the visible state geometry, including stacking order. A hidden shape cannot receive a canvas click. |
| Edit slide layout, stacking, chart data, or another unsupported property | Give the operation an explicit Master scope. The numbered-state editor offers only operations it can apply with the stated scope. |

**Shortcut defaults.** Drag uses an animated straight path by default, with an option for an instant teleport. Insertion defaults to Appear and state-scoped deletion defaults to Disappear. The author can set a preferred native entrance or exit. New authored timing and path choices remain available through the Animation Pane. Proposed text replacement is instant. Editing the same target again updates it in place.

**How the editor stays in scope.** Keep the selected state visible during selection. A temporary native editor names the selected click and returns there when the edit finishes. For a multi-object edit, apply the gesture to the whole selection as one operation. If one member cannot take that edit, identify it before changing any member.

**How edits commit.** A completed drag or text edit writes the change automatically. Escape during the edit cancels it. One Undo restores the content and any effects generated by that edit. An object retains its identity, links and later animation targets across a text replacement. State-specific text editing is eligible to ship once the saved presentation can reproduce that behavior in PowerPoint without the add-in.

**What happens when the animation sequence changes.** Follow the selected click’s native anchor when clicks are inserted or reordered. Changing an effect to With Previous or After Previous folds its result into the corresponding click. If the selected anchor disappears or becomes ambiguous, return to Master with an explanation. A pending edit can only write to the object, slide and click where it began. An explicitly added click remains selectable even when its initial appearance matches the previous one.

## What is feasible on desktop PowerPoint

**Showing the result.** The Mac add-in builds each preview on a scratch slide and applies supported size changes there. A future renderer could also set a simple shape’s settled rotation and solid fill on the preview copy. PowerPoint exposes the corresponding animation properties. The displayed object and its selection handles must share the same transformed geometry. This makes it possible to grab the visible corner of a rotated rectangle. Accurate resize and rotation handles also need hit testing against the transformed shape. [Scale effects](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.scaleeffect) · [Rotation effects](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.rotationeffect) · [Color effects](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.coloreffect)

**Writing the result.** For ordinary shapes, Timeline can own the resize and rotation handles and a solid-fill control. One completed gesture supplies the desired endpoint. The add-in can then adjust a native effect or create one on the selected click. This is practical for a first implementation. Applying that guarantee to arbitrary PowerPoint ribbon and keyboard edits is a separate problem. Each supported input needs a way to identify the object and property, recover the earlier value, and commit a single undoable operation. Until that works for a particular native tool, give the user the scoped Timeline control or label the native action as a Master edit before it happens.

**Resizing text has two meanings.** Scaling a whole label enlarges its letters and its box together. Widening the text box while keeping the font size can rewrap its lines. The Timeline scale handle means whole-object scaling. Text reflow needs a different representation and remains a Master operation until a state-specific layout can be reproduced.

**Text replacement.** Begin with standalone plain-text labels that pass the replacement tests. For a paragraph build, those tests include preserving the timing of each reveal as its text changes.

## Playback checks before enabling a property

1. **Identical pictures.** Put a returning Pulse on Click 1. Start and Click 1 look alike, and both stops survive saving and reopening.
2. **Combined effects.** Add a held red fill After Previous to that pulse. Click 1 ends red at the original size. Enable rewind on the fill. Click 1 now ends at the prior color and still consumes one click.
3. **Independent properties.** Move a label on Click 2, change its text on Click 3, and give it a later destination on Click 4. It holds the Click 2 position through Click 3 and reaches the Click 4 destination. Click 1 keeps both its original position and wording.
4. **Visibility and input.** Exit an object on Click 2, then click where it used to be. The editor stays at Click 2 and the object receives no input. On a later entrance it becomes selectable at its displayed position.
5. **Native delivery.** Repeat the edit, cancel, undo, redo, save, close, and reopen. Check the earlier, selected and later clicks in an ordinary PowerPoint Slide Show with the add-in closed. Check the click count and timing as well as the picture.
6. **Path versus endpoint.** Drag a box to B at Click 2. Change the move to a two-second arc ending at B. Confirm the same settled picture and one click. Move the end of the arc to C. Confirm the new destination in the preview and in Slide Show.
7. **Replacement eligibility.** Swap the wording of a label on Click 2, then move it on Click 3. Check both versions and the later move after save and reopen. Repeat with a click-trigger target. Offer the swap only if the trigger still operates on the visible label.

## Where 2.7 stands

The Mac build provides configurable drag, create and state-scoped delete shortcuts. **Add Animation…** shows the destination click for each effect category. On ordinary slides a position edit now carries forward to the next authored move. Legacy slides with separate state copies keep their explicit poses. In a numbered state the canvas owns the drag from mouse-down through release. The topmost visible object follows the pointer, and one release writes its endpoint to the native sequence. Earlier states and the shape’s physical Master position are preserved. Clicking a visible, editable object selects its native shape for the Animations ribbon. Delete on a directly selected, movable projected object offers the same scope as **right-click → Delete Here**. A local keyboard responder handles this selection on Macs without Accessibility access. State artwork remains visible during native placement, with a localized opening for the native text caret during typing. Native text, formatting and Master edits go to PowerPoint.

The preview supports common whole-object entrances and exits, straight motion paths and standard Grow/Shrink. In the Mac 2.7.2 build, a native color-only effect can leave the preview at its original fill, line or text color. An otherwise movable object stays draggable at its displayed position. The saved slide plays the native color effect. Entry-time automatic sequences and object-triggered slides still use Master. State-specific text replacement, resizing and recoloring remain design targets.
