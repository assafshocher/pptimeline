import AppKit

// Exercises the shipped palette menus and the complete canvas gesture. Native
// screen input and PowerPoint are not used by this driver.
@main struct AuthoringUI {
    static func main() throws {
        let app = NSApplication.shared
        app.setActivationPolicy(.prohibited)
        let suiteName = "local.slideflow.timeline.qa." + UUID().uuidString
        let store = UserDefaults(suiteName:suiteName)!
        defer { store.removePersistentDomain(forName:suiteName) }
        let ui = TimelineUI(defaults:store)
        defer { ui.hide() }
        let panels = Mirror(reflecting:ui).children.compactMap { $0.value as? NSPanel }
        let bar = panels.first { $0.title == "PPTimeline" }!
        for panel in panels { panel.alphaValue = 0 }
        let x = (NSScreen.screens.map { $0.frame.maxX }.max() ?? 3000) + 100
        let paper = NSRect(x:x+30,y:40,width:320,height:180)
        let host = NSRect(x:x,y:0,width:1000,height:700)
        let size = NSSize(width:640,height:360)
        func artwork(at origin:CGPoint = CGPoint(x:100,y:75)) -> NSImage {
            NSImage(size:size,flipped:false) { bounds in
                NSColor.white.setFill(); bounds.fill()
                NSColor.systemRed.setFill()
                NSRect(x:origin.x,y:size.height-origin.y-100,width:200,height:100).fill()
                return true
            }
        }
        let image = artwork()
        let back = TimelineItem(key:"9",name:"Lower",rect:NSRect(x:50,y:50,width:200,height:100),movable:true,image:nil)
        let front = TimelineItem(key:"10",name:"Upper",rect:NSRect(x:100,y:75,width:200,height:100),movable:true,image:nil)
        let states = (0...6).map { i in TimelineState(index:i,title:i == 0 ? "Start" : "After click \(i)",image:image,items:i >= 4 ? [back,front] : [back]) }
        let scene = TimelineScene(token:"qa",size:size,master:image,states:states,background:.white,backgroundImage:nil)

        func require(_ ok:Bool,_ message:String)throws { if !ok { throw HostError(message) } }
        var clicks:[String] = []
        ui.onObjectClick = { _,item in clicks.append(item.key) }
        var preferences:[AnimationDefaults] = []
        var moves:[(Int,String,CGPoint)] = []
        var added:[(Int,String,String,Int)] = []
        var removed:[(Int,String,String)] = []
        var scopeMenus = 0, scopeFailure:Error?
        var scopeChoice = "Only this state"
        var whileChoosing: (() -> Void)?
        ui.onDefaultsChanged = { preferences.append($0) }
        ui.onMove = { moves.append(($0,$1.key,$2)) }
        ui.onAddAnimation = { added.append(($0,$1.key,$2,$3)) }
        ui.onHide = { removed.append(($0,$1.key,$2)) }
        func show(_ index:Int) { ui.present(scene:scene,state:index,slideFrame:paper,windowFrame:host) }
        func press(_ help:String)throws {
            let button = bar.contentView?.subviews.compactMap { $0 as? NSButton }.first { $0.toolTip == help }
            guard let button,button.isEnabled,button.sendAction(button.action,to:button.target) else { throw HostError("Missing control " + help) }
        }
        func submenu(_ menu:NSMenu,_ prefix:String)throws -> NSMenu {
            guard let item=menu.items.first(where:{$0.title.hasPrefix(prefix)}),let group=item.submenu else { throw HostError("Missing submenu " + prefix) }
            return group
        }
        func perform(_ menu:NSMenu,_ title:String)throws {
            guard let item=menu.item(withTitle:title),item.isEnabled,let action=item.action,
                  app.sendAction(action,to:item.target,from:item) else {throw HostError("Missing enabled command " + title)}
        }
        ui.presentDeleteScopeForTesting = { menu in
            scopeMenus += 1
            do {
                try require(menu.items.filter { $0.isEnabled && !$0.isSeparatorItem }.map(\.title) ==
                        ["Only this state","This and following states","Cancel"],"Delete scope choices or ordering changed")
                try require(menu.item(withTitle:"Only this state")?.keyEquivalent == "\r","Unmodified Return should choose only this state")
                whileChoosing?()
                try perform(menu,scopeChoice)
            } catch { scopeFailure = error }
        }
        show(4)
        let canvas = panels.first { $0.title == "PPTimeline state" && $0.isVisible }!
        guard let view = canvas.contentView else {throw HostError("Missing state artwork")}
        func send(_ type:NSEvent.EventType,_ point:CGPoint) throws {
            let windowPoint = view.convert(point,to:nil)
            guard let event=NSEvent.mouseEvent(with:type,location:windowPoint,modifierFlags:[],timestamp:0,windowNumber:canvas.windowNumber,
                                               context:nil,eventNumber:0,clickCount:1,pressure:1) else {throw HostError("Missing test event")}
            canvas.sendEvent(event)
        }
        func red(at point:CGPoint) throws -> Bool {
            guard let rep = view.bitmapImageRepForCachingDisplay(in:view.bounds) else { throw HostError("No AppKit raster") }
            view.cacheDisplay(in:view.bounds,to:rep)
            let x = Int(point.x*CGFloat(rep.pixelsWide)/view.bounds.width)
            let y = Int(point.y*CGFloat(rep.pixelsHigh)/view.bounds.height)
            guard let c = rep.colorAt(x:x,y:y)?.usingColorSpace(.sRGB) else { throw HostError("No pixel") }
            return c.redComponent > 0.75 && c.greenComponent < 0.48 && c.blueComponent < 0.48
        }
        let fresh = AnimationDefaults.load(from:store)
        try require(fresh.move == "path" && fresh.entrance == 1 && fresh.exit == 1,"Factory settings")
        store.set(["entrance":52,"exit":52],forKey:"StateEditAnimations")
        let sanitized = AnimationDefaults.load(from:store)
        try require(sanitized.entrance == 52 && sanitized.exit == 1,"Shimmer must remain an entrance; invalid exit resets to Disappear")
        store.removeObject(forKey:"StateEditAnimations")
        let menu = ui.toolsMenu()
        try require(try submenu(menu,"Delete ·").item(withTitle:"Shimmer") == nil,"Shimmer offered as default exit")
        try require(try submenu(menu,"Create ·").items.count == 53,"Entrance catalog is incomplete")
        try require(try submenu(menu,"Delete ·").items.count == 52,"Exit catalog is incomplete")
        try perform(try submenu(menu,"Drag ·"),"Sudden Teleport")
        try perform(try submenu(menu,"Create ·"),"Fade")
        try perform(try submenu(menu,"Delete ·"),"Wipe")
        let chosen = AnimationDefaults.load(from:store)
        try require(chosen.move == "teleport" && chosen.entrance == 10 && chosen.exit == 22 && preferences.last == chosen,"Updated per-operation defaults or event")
        let refreshed = ui.toolsMenu()
        try require(try submenu(refreshed,"Drag · Teleport").item(withTitle:"Sudden Teleport")?.state == .on, "Missing preferred drag checkmark")
        for (prefix,effect) in [("Create · Fade","Fade"),("Delete · Wipe","Wipe")] {
            try require(try submenu(refreshed,prefix).item(withTitle:effect)?.state == .on,"Missing saved preset")
        }

        try require(!canvas.ignoresMouseEvents,"Numbered slide passes direct body drags to the base")
        try send(.leftMouseDown,CGPoint(x:65,y:50))
        try send(.leftMouseUp,CGPoint(x:65,y:50))
        try require(clicks == [front.key] && moves.isEmpty,"A click did not select the projected upper object by ID")
        try require(ui.keyboardDeleteTarget?.key == front.key,"A numbered direct click did not authorize scoped Delete")
        ui.requestKeyboardDelete(state:3,item:front)
        ui.requestKeyboardDelete(state:4,item:back)
        try require(scopeMenus == 0 && removed.isEmpty,"A different click/object received a keyboard delete")
        try send(.leftMouseDown,CGPoint(x:65,y:50))
        try require(ui.hasStateDrag && ui.keyboardDeleteTarget == nil,"A drag kept the old Delete authorization")
        show(4)
        let destination = CGPoint(x:200,y:64)
        try require(!(try red(at:destination)),"Test target already contained the dragged artwork")
        try send(.leftMouseDragged,CGPoint(x:190,y:60))
        try require(moves.isEmpty && ui.hasStateDrag && (try red(at:destination)),"Artwork did not follow the pointer before release")
        // Re-exported, identical geometry during the physical drag must preserve it.
        let staleFrames = states.map { TimelineState(index:$0.index,title:$0.title,image:artwork(),items:$0.items) }
        let stale = TimelineScene(token:"qa-reexport",size:size,master:image,states:staleFrames,background:.white,backgroundImage:nil)
        ui.present(scene:stale,state:4,slideFrame:paper,windowFrame:host)
        try require(ui.hasStateDrag && (try red(at:destination)),"Background refresh interrupted pointer tracking")
        try send(.leftMouseUp,CGPoint(x:190,y:60))
        try require(!canvas.ignoresMouseEvents && !ui.hasStateDrag && moves.count == 1 && moves[0].0 == 4 && moves[0].1 == front.key &&
                    moves[0].2 == CGPoint(x:350,y:95) && clicks == [front.key],"Direct drag z-order, coordinates, native click or release")
        ui.setBusy(true); ui.setBusy(false)
        show(4)
        try require(try red(at:destination),"A busy cycle or stale render snapped the optimistic drop back")
        ui.resolveStateDrag()
        try require(!(try red(at:destination)),"A rejected move retained its local target")
        // A missing sprite elsewhere need not leave the original behind. Restore
        // the selected object's source from the separate PowerPoint background.
        let white = NSImage(size:size,flipped:false) { bounds in NSColor.white.setFill(); bounds.fill(); return true }
        let distant = TimelineItem(key:back.key,name:back.name,rect:NSRect(x:8,y:8,width:9,height:9),movable:false,image:nil)
        let spritesMissing = TimelineState(index:4,title:"Click 4",image:image,items:[distant,front])
        let partial = TimelineScene(token:"qa-partial",size:size,master:image,states:[spritesMissing],background:.white,backgroundImage:white)
        ui.present(scene:partial,state:4,slideFrame:paper,windowFrame:host)
        try send(.leftMouseDown,CGPoint(x:65,y:50))
        try send(.leftMouseDragged,CGPoint(x:190,y:60))
        try require(try red(at:destination) && !(try red(at:CGPoint(x:70,y:50))),"Old pose stayed visible despite a reconstructible background")
        try send(.leftMouseUp,CGPoint(x:190,y:60))
        let accepted = TimelineItem(key:front.key,name:front.name,rect:NSRect(x:350,y:95,width:200,height:100),movable:true,image:nil)
        let finalFrame = TimelineState(index:4,title:"Click 4",image:artwork(at:accepted.rect.origin),items:[distant,accepted])
        let confirmed = TimelineScene(token:"qa-ack",size:size,master:image,states:[finalFrame],background:.white,backgroundImage:white)
        ui.present(scene:confirmed,state:4,slideFrame:paper,windowFrame:host)
        try require(try red(at:destination),"Confirmed geometry snapped back after drop")
        try require(ui.keyboardDeleteTarget == nil,"A drop was authorized before native confirmation")
        ui.resolveStateDrag()
        ui.confirmMovedDeleteTarget(state:4,key:front.key)
        try require(ui.keyboardDeleteTarget?.key == front.key,"The native-confirmed projected drag could not be deleted")
        try send(.leftMouseDown,destination)
        try send(.leftMouseDragged,CGPoint(x:204,y:64))
        try send(.leftMouseUp,destination)
        try require(moves.count == 2 && !ui.hasStateDrag && clicks == [front.key],"Returning to the same spot committed an empty move")
        try send(.leftMouseDown,destination)
        try send(.leftMouseDragged,CGPoint(x:204,y:66))
        try send(.leftMouseUp,CGPoint(x:204,y:66))
        try require(moves.count == 3 && moves.last?.2 == CGPoint(x:358,y:99),"A second drag did not start at the confirmed target")
        show(4)
        let actions = ui.actionsMenu(for:front)
        try require(TimelinePresets.destinationClick(for:"entrance",at:0) == 1 &&
                    TimelinePresets.destinationClick(for:"hide-state",at:4) == 4, "Start entrance or scoped exit destination")
        let animation = try submenu(actions,"Add Animation")
        try require(try submenu(animation,"Motion Path · Click 5").items.count == 64,"Motion path catalog")
        try require(try submenu(animation,"Emphasis · Click 5").items.count == 29,"Emphasis catalog")
        let exitChoices = try submenu(animation,"Exit · Click 5")
        try require(exitChoices.items.count == 52 && exitChoices.item(withTitle:"Shimmer") == nil,"Unsupported Shimmer exit offered")
        try perform(try submenu(animation,"Entrance · Click 4"),"Shimmer")
        try perform(exitChoices,"Fold")
        try require(added.map { $0.3 } == [52,53] && added.map { $0.2 } == ["entrance","exit"],"Filtering Shimmer changed adjacent native preset IDs")
        added.removeAll()
        try perform(try submenu(animation,"Emphasis · Click 5"),"Grow/Shrink")
        try require(added.count == 1 && added[0].0 == 4 && added[0].1 == front.key && added[0].2 == "effect" && added[0].3 == 59,"Add animation anchor or preset")
        try perform(ui.toolsMenu(),"Delete at This Click…")
        if let scopeFailure { throw scopeFailure }
        try require(scopeMenus == 1 && removed.count == 1 && removed[0].0 == 4 && removed[0].1 == front.key &&
                    removed[0].2 == "hide-state","Tools deletion targeted the wrong shape, click or scope")
        scopeChoice = "This and following states"
        try perform(actions,"Delete Here · Wipe")
        if let scopeFailure { throw scopeFailure }
        try require(scopeMenus == 2 && removed.last?.2 == "hide-following","Context-menu deletion skipped the scope choice")
        try send(.leftMouseDown,CGPoint(x:65,y:50))
        try send(.leftMouseUp,CGPoint(x:65,y:50))
        scopeChoice = "Cancel"
        ui.requestKeyboardDelete(state:4,item:front)
        if let scopeFailure { throw scopeFailure }
        try require(scopeMenus == 3 && removed.count == 2,"Cancelling keyboard deletion wrote an exit")
        scopeChoice = "Only this state"
        whileChoosing = { show(3) }
        ui.requestKeyboardDelete(state:4,item:front)
        if let scopeFailure { throw scopeFailure }
        try require(scopeMenus == 4 && removed.count == 2 && ui.keyboardDeleteTarget == nil,"A stale chooser wrote to a different click")
        whileChoosing = nil

        // An old open menu is harmless if selection, slide, or state moved.
        show(0)
        try perform(try submenu(animation,"Emphasis · Click 5"),"Spin")
        try require(added.count == 1,"Stale menu targeted a different state")
        try require(try submenu(ui.toolsMenu(),"Select Object").items.map(\.title) == ["Lower"],"An invisible shape was offered")
        try require(ui.toolsMenu().item(withTitle:"Delete at This Click…")?.isEnabled == false,"Delete would erase a shape at Start")
        try send(.leftMouseDown,CGPoint(x:280,y:165))
        try send(.leftMouseUp,CGPoint(x:280,y:165))
        try require(moves.count == 3 && !canvas.ignoresMouseEvents,"An empty click grabbed the source slide or emitted a move")
        try perform(ui.toolsMenu(),"Draw with PowerPoint’s Insert Tool")
        try require(canvas.ignoresMouseEvents,"Place did not arm native tool placement")
        ui.showNativeEditing()
        try require(canvas.ignoresMouseEvents && canvas.isVisible,"Native edit retained the pointer or exposed Master")
        for tool in ["Use compact scrubber","Shrink to corner","Expand filmstrip"] {
            try press(tool)
            try require(bar.contentView?.subviews.compactMap { $0 as? NSButton }.contains(where:{ $0.toolTip == "Timeline tools and animation defaults" }) == true,"Missing defaults in a palette size")
        }
        var many:[TimelineItem] = []
        for id in 0..<140 {
            let left = CGFloat(id % 20)*25
            let top = CGFloat(id / 20)*30
            let rect = NSRect(x:left,y:top,width:20,height:24)
            many.append(TimelineItem(key:String(id),name:"Item "+String(id),rect:rect,movable:true,image:nil))
        }
        var long:[TimelineState] = []
        for step in 0...40 {
            long.append(TimelineState(index:step,title:"Click "+String(step),image:image,items:many))
        }
        let large = TimelineScene(token:"dense",size:size,master:image,states:long,background:.white,backgroundImage:nil)
        ui.present(scene:large,state:1,slideFrame:paper,windowFrame:host)
        let scroll = bar.contentView?.subviews.compactMap { $0 as? NSScrollView }.first
        try require(scroll != nil && app.windows.filter{ $0.title == "PPTimeline move handle" && $0.isVisible }.isEmpty,
                    "Dense state allocated a floating window per shape")
        let started = ProcessInfo.processInfo.systemUptime
        for step in 2...35 { ui.present(scene:large,state:step,slideFrame:paper,windowFrame:host) }
        let elapsed = ProcessInfo.processInfo.systemUptime-started
        try require(scroll === bar.contentView?.subviews.compactMap { $0 as? NSScrollView }.first,
                    "Scrubbing rebuilt the loaded filmstrip")
        try perform(try submenu(ui.toolsMenu(),"Select Object"),"Item 87")
        try require(try submenu(ui.toolsMenu(),"Select Object").item(withTitle:"Item 87")?.state == .on,
                    "Dense state selection did not retain the selected shape")
        try require(ui.keyboardDeleteTarget == nil,"An indirect menu selection intercepted PowerPoint's Delete key")
        try send(.leftMouseDown,CGPoint(x:3,y:4))
        try send(.leftMouseDragged,CGPoint(x:9,y:8))
        try send(.leftMouseUp,CGPoint(x:9,y:8))
        try require(moves.last?.1 == "0" && moves.last?.0 == 35, "Dense state object did not receive a direct drag")
        ui.resolveStateDrag()
        let managed = TimelineItem(key:front.key,name:"Tracked",rect:front.rect,movable:true,image:nil,logicalKey:"A")
        let copy = TimelineItem(key:"81",name:"Later title",rect:front.rect,movable:true,image:nil,logicalKey:"A")
        let namesake = TimelineItem(key:"91",name:"Tracked",rect:front.rect,movable:true,image:nil)
        func showRelated(_ later:TimelineItem) {
            let frames = [TimelineState(index:1,title:"Click 1",image:image,items:[managed]),
                          TimelineState(index:2,title:"Click 2",image:image,items:[]),
                          TimelineState(index:3,title:"Click 3",image:image,items:[later])]
            ui.present(scene:TimelineScene(token:"related",size:size,master:image,states:frames,background:.white,backgroundImage:nil),
                       state:1,slideFrame:paper,windowFrame:host)
        }
        func clickFront() throws {
            try send(.leftMouseDown,CGPoint(x:65,y:50))
            try send(.leftMouseUp,CGPoint(x:65,y:50))
        }
        let menusBeforeCopies = scopeMenus
        showRelated(copy); try clickFront()
        ui.requestKeyboardDelete(state:1,item:managed)
        try require(scopeMenus == menusBeforeCopies+1 && removed.last?.2 == "hide-state",
                    "A later managed copy with another native ID and an intervening gap was missed")
        showRelated(namesake); try clickFront()
        ui.requestKeyboardDelete(state:1,item:managed)
        try require(scopeMenus == menusBeforeCopies+1 && removed.last?.1 == managed.key,"An unrelated namesake triggered a scope question")
        show(6); try clickFront()
        ui.requestKeyboardDelete(state:6,item:front)
        try require(scopeMenus == menusBeforeCopies+1 && removed.last?.0 == 6,"Last-click deletion must apply immediately")
        ui.setBusy(true); ui.setBusy(false)
        try require(ui.keyboardDeleteTarget == nil,"Busy projection restored obsolete keyboard authority")
        try clickFront(); ui.setNativeDrawingToolActive(true); ui.setNativeDrawingToolActive(false)
        try require(ui.keyboardDeleteTarget == nil,"Native drawing restored obsolete keyboard authority")
        try clickFront(); ui.showNativeEditing(); show(6)
        try require(ui.keyboardDeleteTarget == nil,"Native editing restored obsolete keyboard authority")
        try clickFront(); try send(.leftMouseDown,CGPoint(x:310,y:170)); try send(.leftMouseUp,CGPoint(x:310,y:170))
        try require(ui.keyboardDeleteTarget == nil,"Blank press retained a keyboard target")
        try clickFront()
        try press("Use compact scrubber"); try press("Expand filmstrip")
        try require(ui.keyboardDeleteTarget?.key == front.key,"Resizing the same selection silently released its shortcut")
        var clearedNative = 0
        ui.onClearSelection = { _ in clearedNative += 1 }
        try perform(try submenu(ui.toolsMenu(),"Select Object"),"Lower")
        try require(ui.keyboardDeleteTarget == nil && clearedNative == 1,"An indirect selection left its previous native object exposed")
        show(0); try clickFront()
        try require(ui.keyboardSelectionTarget?.key == back.key && ui.keyboardDeleteTarget == nil,
                    "Start did not target the visible shape independently of scoped deletion")
        // An individual shape export can show its source appearance even when
        // the numbered frame already shows the settled result of an animation.
        // A drag must never replace unrelated parts of the frame with those sprites.
        let originalSprite = NSImage(size:size,flipped:false) { r in NSColor.systemBlue.setFill(); r.fill(); return true }
        let settledSprite = NSImage(size:size,flipped:false) { r in NSColor.systemRed.setFill(); r.fill(); return true }
        let changedColor = TimelineItem(key:"18",name:"Color change",rect:NSRect(x:14,y:10,width:56,height:50),
                                        movable:true,image:originalSprite)
        let movable = TimelineItem(key:front.key,name:front.name,rect:front.rect,movable:true,image:settledSprite)
        let settledFrame = NSImage(size:size,flipped:false) { r in
            NSColor.white.setFill(); r.fill(); NSColor.systemRed.setFill()
            for shape in [changedColor,movable] {
                NSRect(x:shape.rect.minX,y:size.height-shape.rect.maxY,width:shape.rect.width,height:shape.rect.height).fill()
            }
            return true
        }
        let settled = TimelineState(index:4,title:"Click 4",image:settledFrame,items:[changedColor,movable])
        ui.present(scene:TimelineScene(token:"settled",size:size,master:originalSprite,states:[settled],
                                       background:.white,backgroundImage:white),state:4,slideFrame:paper,windowFrame:host)
        let unchanged = CGPoint(x:20,y:14)
        try require(try red(at:unchanged),"The settled color was missing before the drag")
        try send(.leftMouseDown,CGPoint(x:65,y:50))
        try send(.leftMouseDragged,CGPoint(x:190,y:60))
        try require(try red(at:unchanged) && red(at:destination) && !red(at:CGPoint(x:65,y:50)),
                    "Dragging with complete sprites flashed a source appearance over the settled state")
        try send(.leftMouseUp,CGPoint(x:190,y:60))
        ui.setBusy(true)
        try require(try red(at:unchanged) && red(at:destination),"Native commit replaced the displayed drop or numbered artwork")
        ui.setBusy(false)
        ui.resolveStateDrag()

        try send(.leftMouseDown,unchanged)
        let coloredDestination = CGPoint(x:235,y:102)
        try send(.leftMouseDragged,coloredDestination)
        try require(try red(at:coloredDestination) && !red(at:unchanged),
                    "The moved shape reverted to its original blue fill on pointer-down")
        try send(.leftMouseUp,coloredDestination)
        ui.resolveStateDrag()

        show(6); try clickFront(); ui.hide()
        try require(ui.keyboardDeleteTarget == nil,"A hidden editor intercepted Delete")
        if let scopeFailure { throw scopeFailure }
        print(String(format:"Dense state UI: 140 objects, 41 states, 34 cached frame changes in %.1f ms",elapsed*1000))
        print("PASS projected dragging and selection, scoped deletion from the keyboard and menus, managed copies, stale or cancelled choices, dense slides and animation defaults.")
    }
}
