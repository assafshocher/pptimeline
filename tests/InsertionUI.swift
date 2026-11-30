import AppKit

// Uses off-screen slide panels, an invisible palette, and local responder events.
@main
struct InsertionUI {
    static func main() throws {
        let app = NSApplication.shared
        app.setActivationPolicy(.prohibited)
        let ui = TimelineUI()
        let panels = Mirror(reflecting:ui).children.compactMap { $0.value as? NSPanel }
        guard let bar = panels.first(where:{ $0.title == "PPTimeline" }) else { throw HostError("Missing palette") }
        let overlays = panels.filter { $0 !== bar }
        func expect(_ ok: Bool, _ message: String) throws { if !ok { throw HostError(message) } }
        try expect(overlays.count == 2 && overlays.allSatisfy(\.ignoresMouseEvents),"Slide previews must pass mouse input to PowerPoint")
        try expect(panels.allSatisfy { !$0.canBecomeKey && !$0.canBecomeMain },"Keyboard focus can leave PowerPoint")
        bar.alphaValue = 0
        defer { ui.hide() }
        let art = NSImage(size:NSSize(width:640,height:360))
        let box = TimelineItem(key:"1",name:"Box",rect:NSRect(x:20,y:15,width:50,height:40),movable:true,image:nil)
        let caption = TimelineItem(key:"2",name:"Caption",rect:NSRect(x:80,y:85,width:180,height:60),movable:true,image:nil)
        let states = [[caption],[caption,box],[box]].enumerated().map {
            TimelineState(index:$0.offset,title:"State \($0.offset)",image:art,items:$0.element)
        }
        let scene = TimelineScene(token:"test",size:art.size,master:art,states:states,background:.white,backgroundImage:nil)
        let outside = (NSScreen.screens.map { $0.frame.maxX }.max() ?? 3000) + 20
        var host = NSRect(x:outside,y:0,width:1024,height:700)
        let paper = NSRect(x:outside+30,y:40,width:320,height:180)
        var closed = 0, requested: Int?
        ui.onState = { requested = $0 }
        ui.onClose = { closed += 1 }
        func views(_ root: NSView) -> [NSView] { [root] + root.subviews.flatMap(views) }
        func buttons() -> [NSButton] { bar.contentView.map(views)?.compactMap { $0 as? NSButton } ?? [] }
        func press(_ key: String) throws {
            guard let b = buttons().first(where:{ $0.toolTip == key }), b.isEnabled,
                  b.sendAction(b.action,to:b.target) else { throw HostError("Cannot press " + key) }
        }
        func drawFromTools() throws {
            guard let item=ui.toolsMenu().item(withTitle:"Draw with PowerPoint’s Insert Tool"),item.isEnabled,
                  let action=item.action,app.sendAction(action,to:item.target,from:item) else { throw HostError("Could not invoke the Tools drawing command") }
        }
        func grips() -> [NSWindow] { app.windows.filter { $0.title == "PPTimeline move handle" && $0.isVisible } }
        func exposed() -> Bool { bar.isVisible && overlays.allSatisfy { !$0.isVisible } && grips().isEmpty }
        func editStatus() -> String? {
            bar.contentView?.subviews.compactMap { ($0 as? NSTextField)?.stringValue }
                .first { $0.hasPrefix("PowerPoint edit · ") }
        }
        func layoutCheck() throws {
            try expect(!buttons().contains { ["Add objects","Back to timeline","Done"].contains($0.title) },"An insertion mode button remains")
            let direct = bar.contentView?.subviews.compactMap { $0 as? NSButton } ?? []
            guard let bounds = bar.contentView?.bounds else { throw HostError("Missing control surface") }
            try expect(!direct.contains { ["Draw","Add Animation…","Add","Delete Here","Place"].contains($0.title) },"Secondary tools appeared as main actions")
            for b in direct where b.title == "+ State" {
                let ideal = b.cell?.cellSize.width ?? b.intrinsicContentSize.width
                try expect(b.frame.width >= ideal.rounded(.up),"Visible action label is clipped: " + b.title + " (width \(b.frame.width), needs \(ideal))")
            }
            for (i,first) in direct.enumerated() {
                try expect(bounds.contains(first.frame),"Clipped " + first.title)
                for second in direct.dropFirst(i+1) {
                    try expect(!first.frame.intersects(second.frame),"Overlapping " + first.title + " and " + second.title)
                }
            }
        }
        func preview() { ui.present(scene:scene,state:2,slideFrame:paper,windowFrame:host) }

        preview()
        guard let canvas = overlays.first(where:{$0.isVisible}), let view = canvas.contentView else { throw HostError("Missing protected state canvas") }
        func paintedNative() -> Bool { bar.isVisible && canvas.isVisible && canvas.ignoresMouseEvents && grips().isEmpty }
        func pixel(_ x:CGFloat,_ y:CGFloat) throws -> NSColor {
            guard let rep=view.bitmapImageRepForCachingDisplay(in:view.bounds) else { throw HostError("Cannot capture state artwork") }
            view.cacheDisplay(in:view.bounds,to:rep)
            guard let c=rep.colorAt(x:Int(x*CGFloat(rep.pixelsWide)),y:Int(y*CGFloat(rep.pixelsHigh)))?.usingColorSpace(.deviceRGB)
                else { throw HostError("Cannot sample state artwork") }
            return c
        }
        func event(_ type:NSEvent.EventType,_ point:CGPoint) throws {
            guard let e = NSEvent.mouseEvent(with:type,location:view.convert(point,to:nil),modifierFlags:[],timestamp:0,
                windowNumber:canvas.windowNumber,context:nil,eventNumber:0,clickCount:1,pressure:1) else { throw HostError("Missing local event") }
            canvas.sendEvent(e)
        }
        func gesture(_ start:CGPoint,_ end:CGPoint) throws {
            try event(.leftMouseDown,start); try event(.leftMouseDragged,end); try event(.leftMouseUp,end)
        }
        var moves:[(Int,String,CGPoint)] = []
        ui.onMove = { moves.append(($0,$1.key,$2)) }
        var cleared: [Int] = []
        ui.onClearSelection = { cleared.append($0) }
        try gesture(CGPoint(x:250,y:150),CGPoint(x:250,y:150))
        try expect(cleared == [2] && moves.isEmpty && !canvas.ignoresMouseEvents,
                   "Blank canvas failed to clear PowerPoint's prior selection on the selected click")
        // Try both bodies in both directions. Invisible shapes must consume the
        // gesture as empty slide space instead of passing it to a native shape.
        for index in [0,1,2,1,0] {
            ui.present(scene:scene,state:index,slideFrame:paper,windowFrame:host)
            for item in [box,caption] {
                let start = CGPoint(x:item.rect.midX/2,y:item.rect.midY/2)
                let end = CGPoint(x:start.x+10,y:start.y-5)
                let before = moves.count
                try expect(!canvas.ignoresMouseEvents,"Canvas exposed the base during ordinary state editing")
                try gesture(start,end)
                if states[index].items.contains(where:{$0.key == item.key}) {
                    try expect(moves.count == before+1 && moves.last?.0 == index && moves.last?.1 == item.key &&
                        moves.last?.2 == CGPoint(x:item.rect.minX+20,y:item.rect.minY-10),"Wrong visible body or transformed drag target")
                    ui.resolveStateDrag()
                } else { try expect(moves.count == before,"A hidden object accepted a drag") }
            }
        }
        preview()
        ui.setBusy(true)
        let counted = moves.count
        try gesture(CGPoint(x:20,y:15),CGPoint(x:30,y:10))
        try expect(!canvas.ignoresMouseEvents && moves.count == counted,"Busy projection leaked a native or timeline drag")
        ui.setBusy(false)
        ui.setNativeDrawingToolActive(true)
        try expect(canvas.ignoresMouseEvents,"An explicitly armed native drawing tool could not place a shape")
        ui.nativePlacementMouseDown(at:CGPoint(x:paper.midX,y:paper.midY),confirmed:true)
        try expect(paintedNative(),"Starting native placement exposed the Master slide or intercepted native drawing")
        ui.nativePlacementMoved(to:CGPoint(x:paper.midX+50,y:paper.midY-35))
        let guide = try pixel(0.54,0.56)
        try expect(guide.alphaComponent > 0.95 && guide.greenComponent < 0.99,"No painted feedback appeared during native placement (\(guide))")
        ui.setNativeDrawingToolActive(false)
        try expect(canvas.isVisible && !canvas.ignoresMouseEvents,"State remained exposed after native placement")
        ui.setNativeDrawingToolActive(true,confirmed:true)
        ui.nativePlacementMouseDown(at:CGPoint(x:host.midX,y:host.maxY-5),confirmed:true)
        try expect(canvas.isVisible && !canvas.ignoresMouseEvents,"Choosing another ribbon tool left the slide exposed")
        let startPoint = CGPoint(x:box.rect.midX/2,y:box.rect.midY/2)
        let endPoint = CGPoint(x:startPoint.x+18,y:startPoint.y+10)
        try event(.leftMouseDown,startPoint); try event(.leftMouseDragged,endPoint)
        ui.observeGestureButton(false,at:0); ui.observeGestureButton(false,at:0.4)
        try expect(ui.hasStateDrag,"Accessibility input was discarded because the hardware button was never down")
        ui.observeGestureButton(true,at:0.5); ui.observeGestureButton(false,at:1)
        try expect(ui.hasStateDrag,"A normal queued mouse-up was cancelled too soon")
        ui.observeGestureButton(false,at:1.3)
        try event(.leftMouseUp,endPoint)
        try expect(!ui.hasStateDrag && moves.count == counted,"A missed mouse-up produced a delayed write")
        try event(.leftMouseDown,startPoint);try event(.leftMouseDragged,endPoint)
        ui.setBusy(true);try event(.leftMouseUp,endPoint);ui.setBusy(false)
        try expect(moves.count == counted,"Going busy during a drag committed stale geometry")
        try event(.leftMouseDown,startPoint);try event(.leftMouseDragged,endPoint)
        ui.setGeometry(slideFrame:paper.offsetBy(dx:15,dy:20),windowFrame:host)
        try event(.leftMouseUp,endPoint)
        try expect(moves.count == counted,"Changing the zoom/paper geometry during a drag committed a wrong destination")
        preview()
        ui.setNativeDrawingToolActive(true)
        ui.nativePlacementMouseDown(at:CGPoint(x:paper.midX,y:paper.midY),confirmed:false)
        ui.observeGestureButton(true,at:1.5);ui.observeGestureButton(false,at:2);ui.observeGestureButton(false,at:2.4)
        try expect(canvas.isVisible && !canvas.ignoresMouseEvents,"Missing placement mouse-up left subsequent drags exposed")
        ui.suspendForDrawingPicker()
        try expect(ui.drawingPickerSuspended && canvas.isVisible && !canvas.ignoresMouseEvents && !bar.isVisible,
                   "An ordinary unarmed Insert gallery exposed Master")
        try gesture(startPoint,endPoint)
        try expect(moves.count == counted,"An open Insert gallery leaked a state move")
        ui.resumeDrawingAfterPicker()
        try expect(bar.isVisible && !canvas.ignoresMouseEvents,"Cancelling the gallery lost the interactive state")
        // A native menu can occupy exactly the point where the state shape is.
        // Its click belongs to the menu. The protected shield remains until resume.
        ui.setNativeDrawingToolActive(true)
        ui.onDrawingSurface = { _ in .picker }
        ui.nativePlacementMouseDown(at:CGPoint(x:paper.midX,y:paper.midY),confirmed:false)
        try expect(ui.drawingPickerSuspended && !canvas.ignoresMouseEvents && !bar.isVisible && !ui.hasStateDrag,
                   "Choosing a menu item consumed Draw, exposed the base, or left the palette above the menu")
        try gesture(startPoint,endPoint)
        try expect(moves.count==counted,"The picker shield accepted an unintended state move")
        ui.setNativeDrawingToolActive(true,confirmed:true)
        try expect(ui.drawingPickerSuspended,"A late tool notification bypassed the host's validation")
        ui.resumeDrawingAfterPicker()
        try expect(bar.isVisible && canvas.ignoresMouseEvents,"The same slide did not regain its one-shot Draw")
        ui.onDrawingSurface = { _ in .other }
        ui.nativePlacementMouseDown(at:CGPoint(x:paper.midX,y:paper.midY),confirmed:false)
        try expect(!ui.awaitingNativePlacement && !canvas.ignoresMouseEvents,"A different document inherited drawing pass-through")
        ui.onDrawingSurface=nil
        ui.setNativeDrawingToolActive(true);ui.suspendForDrawingPicker();ui.hide();preview()
        try expect(!ui.awaitingNativePlacement && !canvas.ignoresMouseEvents,"A closed/hidden session retained Draw")
        let stamp=PlacementMarkers.Stamp(modified:Date(timeIntervalSince1970:1),inode:41)
        let fresh=PlacementMarkers.Stamp(modified:Date(timeIntervalSince1970:2),inode:42)
        let old=PlacementMarkers(shape:stamp,settled:nil)
        try expect(!old.finished(since:old) && !PlacementMarkers().finished(since:old) &&
                   PlacementMarkers(shape:fresh).finished(since:old) && PlacementMarkers(settled:fresh).finished(since:old),
                   "A stale native marker consumed Draw or a new placement failed to settle")
        let ticket=UUID(),watch=PlacementWatch(window:19,click:2,key:"file/slide",ticket:ticket,initial:old)
        let live:NativeStepStatus = .editing(NativeSteps(key:"file/slide",lastClick:3,revision:"R",watchedClick:2,reason:"",effects:3))
        try expect(watch.matches(window:19,key:"file/slide",click:2,ticket:ticket,status:live) &&
                   !watch.matches(window:22,key:"file/slide",click:2,ticket:ticket,status:live) &&
                   !watch.matches(window:19,key:"new slide",click:2,ticket:ticket,status:live) &&
                   !watch.matches(window:19,key:"file/slide",click:1,ticket:ticket,status:live) &&
                   !watch.matches(window:19,key:"file/slide",click:2,ticket:UUID(),status:live) &&
                   !watch.matches(window:19,key:"file/slide",click:2,ticket:ticket,status:.showing),
                   "Draw scope did not isolate window, native slide, click, request, and playback")
        func windowRow(_ id:Int,_ level:NSWindow.Level,_ name:String)->[String:Any] {
            [kCGWindowOwnerPID as String:7,kCGWindowNumber as String:id,kCGWindowLayer as String:level.rawValue,
             kCGWindowBounds as String:CGRect(x:0,y:0,width:800,height:560).dictionaryRepresentation,kCGWindowName as String:name]
        }
        let doc=windowRow(19,.normal,"Deck"),secondDoc=windowRow(20,.normal,"Second deck")
        let gallery=windowRow(21,.popUpMenu,""),sheet=windowRow(23,.modalPanel,"Open")
        try expect(PowerPointWindow.drawingPicker(in:[gallery,doc],pid:7,attachedTo:19) &&
                   PowerPointWindow.drawingPicker(in:[doc],pid:7,attachedTo:19,insertMenuSelected:true) &&
                   !PowerPointWindow.drawingPicker(in:[gallery,secondDoc,doc],pid:7,attachedTo:19) &&
                   !PowerPointWindow.drawingPicker(in:[sheet,doc],pid:7,attachedTo:19,insertMenuSelected:true) &&
                   !PowerPointWindow.drawingPicker(in:[gallery],pid:7,attachedTo:19),
                   "Only an actual picker over the attached editor can suspend Draw")
        let locked = TimelineItem(key:"3",name:"Locked",rect:box.rect,movable:false,image:nil)
        let lockedFrame = TimelineState(index:1,title:"Click 1",image:art,items:[box,locked])
        let lockedScene = TimelineScene(token:"locked",size:scene.size,master:art,states:[lockedFrame],background:.white,backgroundImage:nil)
        ui.present(scene:lockedScene,state:1,slideFrame:paper,windowFrame:host)
        try gesture(CGPoint(x:20,y:15),CGPoint(x:30,y:10))
        try expect(moves.count == counted && !canvas.ignoresMouseEvents,"A view-only front object leaked a drag to the movable object behind")

        for width: CGFloat in [1024,214] {
            host.size.width = width
            ui.setBackdropFrame(host)
            for mode in ["filmstrip","compact","corner"] {
                preview()
                if mode == "compact" { try press("Use compact scrubber") }
                if mode == "corner" { try press("Shrink to corner") }
                try layoutCheck()
                if mode == "filmstrip" {
                    try expect(ui.toolsMenu().item(withTitle:"Delete at This Click…") != nil,"Numbered state lost its Tools menu delete command")
                    let normalHeight = bar.frame.height
                    try drawFromTools()
                    try expect(ui.toolsMenu().item(withTitle:"Draw with PowerPoint’s Insert Tool")?.state == .on &&
                        bar.contentView?.subviews.compactMap({($0 as? NSTextField)?.stringValue}).contains(where:{$0.contains("Esc cancels")})==true,
                        "The gear action did not display its armed hint")
                    try drawFromTools()
                    try expect(bar.frame.height == normalHeight,"Cancelling Draw left a blank action row")
                } else {
                    ui.setNativeDrawingToolActive(true)
                    try expect(buttons().contains{ $0.title == "Draw" },"Compact placement was unmarked")
                    try press("Cancel PowerPoint placement")
                }
                try expect(!canvas.ignoresMouseEvents,"Could not cancel Place in this palette size")
                // Geometry updates preserve the protected interactive surface.
                requested = nil
                ui.setGeometry(slideFrame:paper.offsetBy(dx:1,dy:2),windowFrame:host)
                try expect(overlays.allSatisfy(\.isVisible) && !canvas.ignoresMouseEvents &&
                           grips().isEmpty && editStatus() == nil && requested == nil,
                           "An ordinary layout update switched away from the editable state preview")
                ui.setNativePaperFrame(paper)
                ui.setCaretBounds(CGRect(x:scene.size.width/2-12,y:scene.size.height/2-8,width:24,height:16))
                ui.showNativeEditing()
                ui.showNativeEditing()
                let inside=try pixel(0.5,0.5), outsideCaret=try pixel(0.15,0.14)
                try expect(inside.alphaComponent < 0.05 && outsideCaret.alphaComponent > 0.95,
                           "Text entry did not isolate the native caret from the rest of the slide")
                try expect(paintedNative() && editStatus() == "PowerPoint edit · Click 2" && requested == nil,
                           "A confirmed native edit did not expose the editor and identify its state")
                let guards = app.windows.filter { $0.title == "PPTimeline finish text" && $0.isVisible }
                let textPoint = CGPoint(x:paper.midX,y:paper.midY)
                guard let shield = guards.first(where:{ $0.frame.contains(CGPoint(x:paper.minX+4,y:paper.minY+4)) })
                    else { throw HostError("Outside text clicks could reach the underlying Master") }
                try expect(guards.allSatisfy{ !$0.ignoresMouseEvents && !$0.frame.contains(textPoint) },
                           "The live caret cannot receive native clicks")
                func shieldEvent(_ type:NSEvent.EventType,at point:CGPoint) throws {
                    guard let event=NSEvent.mouseEvent(with:type,location:shield.convertPoint(fromScreen:point),modifierFlags:[],
                        timestamp:0,windowNumber:shield.windowNumber,context:nil,eventNumber:0,clickCount:1,pressure:1)
                    else { throw HostError("Cannot exercise native input shield") }
                    shield.sendEvent(event)
                }
                try shieldEvent(.leftMouseDown,at:CGPoint(x:paper.minX+4,y:paper.minY+4))
                try shieldEvent(.leftMouseDragged,at:textPoint)
                try expect(requested == nil && shield.isVisible,"Outside drag released the guard before mouse-up")
                try shieldEvent(.leftMouseUp,at:textPoint)
                try expect(requested == 2 && moves.count == counted,"Outside drag selected or moved a native object instead of ending typing")
                requested = nil
                ui.setGeometry(slideFrame:paper.offsetBy(dx:3,dy:4),windowFrame:host)
                ui.setBackdropFrame(host.insetBy(dx:2,dy:1))
                try expect(paintedNative(),"Geometry refresh exposed the slide during a native edit")
                ui.hide()
                ui.presentNative(scene:scene,state:2,windowFrame:host)
                try expect(paintedNative() && editStatus() == "PowerPoint edit · Click 2","Resuming disturbed native editing")
                try layoutCheck()
                if mode != "filmstrip" {
                    try expect(buttons().contains { $0.title == "2 / 2" },"Native slide lost selected state")
                }
                requested = nil
                try press(mode == "filmstrip" ? "State 2" : "Show selected state preview")
                try expect(requested == 2 && paintedNative(),"The native input surface disappeared before the host confirmed the state")
                preview()
                try expect(overlays.allSatisfy(\.isVisible) && editStatus() == nil,"Could not preview the selected state again")
                ui.setBusy(true)
                requested = nil
                try press(mode == "filmstrip" ? "Master" : "Return to ordinary slide editing")
                try expect(requested == -1 && canvas.isVisible && !canvas.ignoresMouseEvents,"Master exposed the native slide before the controller finished the old click")
                ui.setBusy(false)
                ui.presentNative(scene:scene,state:-1,windowFrame:host)
                ui.showNativeEditing()
                try expect(exposed() && editStatus() == nil,"Master captured input or showed a numbered edit status")
            }
            try press("Expand filmstrip")
        }
        // Native animation edits can change the click count while a text box or the animation
        // pane owns keyboard focus. The bar must update without rendering or covering the slide.
        let added = scene.nativeOutline(lastClick:4)
        let removed = scene.nativeOutline(lastClick:1)
        try expect(added.states.map(\.index) == Array(0...4) && added.states.allSatisfy { $0.image == nil && $0.items.isEmpty },
                   "Passive click outline reused an outdated picture or shape")
        ui.presentNative(scene:added,state:2,windowFrame:host)
        try expect(paintedNative() && buttons().contains { $0.toolTip == "After click 4" } &&
                   bar.contentView?.subviews.contains { ($0 as? NSTextField)?.toolTip == "Timeline · 4 clicks" } == true,
                   "New click missing from native filmstrip or heading")
        requested = nil
        try press("After click 4")
        try expect(requested == 4 && paintedNative(),"A newly discovered frame could not request its rendered preview")
        try press("Use compact scrubber")
        func slider() throws -> NSSlider {
            guard let barView = bar.contentView, let s = views(barView).compactMap({ $0 as? NSSlider }).first else {
                throw HostError("Missing compact state slider")
            }
            return s
        }
        let originalSlider = try slider()
        try expect(originalSlider.maxValue == 4 && originalSlider.numberOfTickMarks == 5,"Compact did not reflect new clicks")
        ui.presentNative(scene:removed,state:-1,windowFrame:host)
        try expect(try slider() === originalSlider && originalSlider.maxValue == 1 && originalSlider.numberOfTickMarks == 2 &&
                   buttons().contains { $0.title == "M / 1" } && exposed(),"Compact lost native focus or its tracking slider after click removal")
        try press("Shrink to corner")
        ui.presentNative(scene:added,state:0,windowFrame:host)
        try expect(buttons().contains { $0.title == "0 / 4" } && editStatus() == "PowerPoint edit · Start" && paintedNative(),
                   "Corner at Start did not show the new click count and edit status")
        ui.presentNative(scene:added,state:4,windowFrame:host)
        try expect(buttons().contains { $0.title == "4 / 4" } && buttons().contains { $0.toolTip == "Next state" && !$0.isEnabled } &&
                   paintedNative(),"Corner last-state controls are stale")
        try press("Close Timeline")
        try expect(closed == 1 && panels.allSatisfy { !$0.isVisible } && grips().isEmpty,"Close left panels open")
        try expect(!app.isActive && app.keyWindow == nil,"Test stole focus")
        print("PASS protected numbered slide, native placement, hidden/locked/busy hit testing, Master, close and same-state preview in every size.")
    }
}
