import AppKit
import Foundation

@main struct HostTests {
    static func main() throws {
        checkPreviewUpdate()
        try checkNativeTimeline()
        let path = FileManager.default.temporaryDirectory.appendingPathComponent("slideflow-bridge-test-" + UUID().uuidString)
        try FileManager.default.createDirectory(at: path, withIntermediateDirectories: false)
        defer { try? FileManager.default.removeItem(at:path) }
        let png = Data(base64Encoded: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/eXsAAAAASUVORK5CYII=")!
        for image in ["master", "state-0", "state-1"] {
            try png.write(to:path.appendingPathComponent(image+".png"))
        }
        let record = ["SCENE\tA7\t960\t540\t1\tPacket\t#A0B0C0",
                      "NOTICE\t1\tThe caption uses its original formatting.",
                      "SHAPE\t0\t12\t5\t8\t48\t50\t1\tPacket α\t1",
                      "SHAPE\t1\t12\t300\t12\t48\t50\t1\tPacket α\t1",
                      "SHAPE\t1\t20\t100\t200\t20\t30\t0\tCaption\t0",
                      "NOTICE\t19\tUnknown state",
                      "NOTICE\t1\tSee Slide Show for playback."].joined(separator:"\r\n")
        try record.write(to:path.appendingPathComponent("scene.tsv"), atomically:true, encoding:.utf8)
        let scene = try SceneFormat.read(at:path)
        precondition(scene.token == "A7" && scene.states.count == 2 && scene.states[1].items[0].key == "20")
        precondition(scene.states[0].items[0].name == "Packet α" && scene.states[0].items[0].movable)
        precondition(scene.states[1].items[1].rect.minX == 300 && !scene.states[1].items[0].movable)
        precondition(scene.states[0].notice == nil && scene.states[1].notice ==
            "The caption uses its original formatting. See Slide Show for playback.")
        precondition(scene.nativeOutline(lastClick:2).states.allSatisfy { $0.notice == nil })
        try checkPreviewNotice(scene)
        let geo = "GEOM\t/path/to/deck.pptx\t257\t100\t25\t1600\t900\t461\t192\t1133\t638"
        try geo.write(to:path.appendingPathComponent("geometry.tsv"), atomically:true, encoding:.utf8)
        let g = try HostGeometry.read(at:path)
        try checkAuthoringBridge(scene,folder:path,key:g.key)
        let frames = g.frames(slideSize:scene.size)
        precondition(frames.backdrop == nil)
        precondition(frames.window.contains(frames.paper))
        let bad = HostGeometry(document:"deck",slide:"5",window:g.window,paper:CGRect(x:-500,y:-600,width:2000,height:1000))
        let fallback = bad.frames(slideSize:scene.size)
        precondition(fallback.backdrop!.contains(fallback.paper))
        try FileManager.default.removeItem(at:path.appendingPathComponent("state-1.png"))
        do { _ = try SceneFormat.read(at:path); preconditionFailure("Missing native preview should fail") } catch {}
        print("PASS UTF-8 scene, layer/hit order, snapshot requirement, screen coordinates and opaque fallback.")
    }

    static func checkAuthoringBridge(_ scene:TimelineScene,folder:URL,key:String) throws {
        let request = folder.appendingPathComponent("request.tsv")
        var calls:[String] = []
        var latestArgs:[String] = []
        var nativeResult = 1
        let sceneFile = folder.appendingPathComponent("scene.tsv")
        let originalScene = try String(contentsOf:sceneFile,encoding:.utf8)
        var returnedScene: String?
        let bridge = PowerPointBridge(folder:folder) { name,args,_ in
            calls.append(name)
            latestArgs = args
            if name == "TLLoad", let returnedScene {
                try returnedScene.write(to:sceneFile,atomically:true,encoding:.utf8)
            }
            return nativeResult
        }
        try bridge.beginInsertion(scene:scene,state:0,entrance:10)
        let initial = try String(contentsOf:request,encoding:.utf8)
        precondition(initial == "\(scene.token)\t0\t10")
        try bridge.updateEntrance(22)
        precondition(latestArgs == [folder.path,"22"])
        let native = NativeSteps(key:key,lastClick:1,revision:"ABC",watchedClick:0,reason:"",effects:2)
        let status = folder.appendingPathComponent("live-steps.tsv")
        try "STEPS\t\(key)\t1\tABC\t1\t\t2".write(to:status,atomically:true,encoding:.utf8)
        calls.removeAll()
        let frame = try bridge.selectCached(scene:scene,state:1,entrance:22,prior:native)
        precondition(frame?.state == 1 && frame?.scene.states[1].image === scene.states[1].image)
        precondition(calls == ["TLSelectCached"])
        try "STEPS\t\(key)\t1\tBCD\t1\t\t2".write(to:status,atomically:true,encoding:.utf8)
        let obsolete = try bridge.selectCached(scene:scene,state:1,entrance:22,prior:native)
        precondition(obsolete == nil)
        nativeResult = 0
        let dirty = try bridge.selectCached(scene:scene,state:1,entrance:22,prior:native)
        precondition(dirty == nil)
        nativeResult = 1
        let item = scene.states[0].items[0]
        try bridge.selectObject(scene:scene,state:0,item:item)
        precondition(calls.last == "TLSelectObject" && latestArgs == [folder.path,scene.token,"0",item.key])
        try bridge.selectObject(scene:scene,state:0,item:nil)
        precondition(calls.last == "TLSelectObject" && latestArgs == [folder.path,scene.token,"0","0"])
        calls.removeAll()
        try bridge.move(scene:scene,state:0,item:item,target:CGPoint(x:51,y:65),style:"teleport")
        let move = try String(contentsOf:request,encoding:.utf8)
        precondition(move.components(separatedBy:"\t").last == "teleport")
        returnedScene = originalScene.replacingOccurrences(of:"SHAPE\t0\t12\t5\t8\t",with:"SHAPE\t0\t12\t50.991\t65.008\t")
        let refreshed = try bridge.sceneAfterMove(state:0,item:item,target:CGPoint(x:51,y:65))
        precondition(calls == ["TLCommit","TLLoad"])
        precondition(refreshed.states[0].image !== scene.states[0].image && refreshed.states[0].items[0].rect.minX == 50.991)
        returnedScene = originalScene
        do {
            _ = try bridge.sceneAfterMove(state:0,item:item,target:CGPoint(x:51,y:65))
            preconditionFailure("The old endpoint cannot acknowledge a completed drag")
        } catch let error as HostError {
            precondition(error.message.contains("different endpoint"))
        }
        precondition(calls == ["TLCommit","TLLoad","TLLoad"]) // A refresh never replays the move.
        for kind in ["entrance","exit","effect","hide"] {
            try bridge.author(scene:scene,state:1,item:item,kind:kind,preset:10)
            let edit = try String(contentsOf:request,encoding:.utf8)
            precondition(edit == [scene.token,"1",item.key,kind,"10"].joined(separator:"\t"))
        }
        print("PASS native selection by ID, fresh move artwork and endpoint validation, and cached navigation.")
    }

    static func checkPreviewUpdate() {
        var update = PreviewUpdate()
        // Clicking an existing object or empty canvas never requests a render.
        update.observe(edit:nil,settled:false)
        precondition(!update.editing && !update.needed)
        update.windowResized()
        precondition(update.canRestore && !update.needsArtwork)
        update.observe(edit:.text,settled:false)
        update.invalidate() // A native animation revision arrives during a text edit.
        update.windowResized()
        precondition(update.editing && !update.canRestore && update.needsArtwork)
        update.observe(edit:.text,settled:true)
        precondition(update.editing && !update.canRestore)
        update.observe(edit:nil,settled:true)
        precondition(!update.editing && update.canRestore)
        update.markFailed()
        update.observe(edit:nil,settled:true)
        precondition(update.needed && !update.canRestore) // Retry by selecting this click.
        update.observe(edit:.text,settled:false)
        update.observe(edit:nil,settled:true)
        precondition(update.canRestore)
        update = PreviewUpdate()
        // Even when the host missed the whole native input gesture, the settled
        // marker makes it capture the new object/content at the same click.
        update.observe(edit:nil,settled:true)
        precondition(update.canRestore && !update.editing)
        update = PreviewUpdate()
        update.observe(edit:.placedShapes,settled:false)
        precondition(update.canRestore && update.needsArtwork && !update.editing)
        update.observe(edit:.text,settled:false)  // A new text box acquired its caret.
        precondition(update.editing && !update.canRestore)
        update.observe(edit:.placedShapes,settled:false)
        precondition(update.canRestore && !update.editing)
        var caret = NativeCaretActivity()
        precondition(!caret.claim(armed:false,keyAge:0.2,eventCount:40))
        precondition(!caret.claim(armed:true,keyAge:10,eventCount:40))
        precondition(caret.claim(armed:true,keyAge:0.2,eventCount:41))
        precondition(!caret.claim(armed:true,keyAge:0.8,eventCount:41))
        precondition(!caret.claim(armed:false,keyAge:0.1,eventCount:45))
        precondition(caret.claim(armed:true,keyAge:0.2,eventCount:45))
        print("PASS ordinary selection, temporary native editing, coalesced settle and same-state retry.")
    }

    static func checkPreviewNotice(_ scene: TimelineScene) throws {
        // Keep the test palette invisible and slide panels outside all displays.
        NSApplication.shared.setActivationPolicy(.prohibited)
        let ui = TimelineUI()
        let panels = Mirror(reflecting:ui).children.compactMap { $0.value as? NSPanel }
        guard let bar = panels.first(where:{ $0.title == "SlideFlow Timeline" }),
              let text = scene.states[1].notice else { throw HostError("Missing preview notice fixture") }
        bar.alphaValue = 0
        defer { ui.hide() }
        let outside = (NSScreen.screens.map { $0.frame.maxX }.max() ?? 3000) + 40
        let window = NSRect(x:outside,y:50,width:800,height:600)
        let paper = window.insetBy(dx:50,dy:50)
        func notice() -> NSTextField? {
            bar.contentView?.subviews.compactMap { $0 as? NSTextField }.first { $0.stringValue == text }
        }
        ui.present(scene:scene,state:1,slideFrame:paper,windowFrame:window)
        precondition(notice() != nil)
        guard let compact = bar.contentView?.subviews.compactMap({ $0 as? NSButton })
                .first(where:{ $0.toolTip == "Use compact scrubber" }),
              compact.sendAction(compact.action,to:compact.target) else { throw HostError("Missing compact scrubber") }
        precondition(notice()?.maximumNumberOfLines == 1 && notice()?.toolTip == text)
        let strip = bar.contentView?.subviews.first { $0 is NSSlider }
        ui.present(scene:scene,state:0,slideFrame:paper,windowFrame:window)
        precondition(notice() == nil)
        ui.present(scene:scene,state:1,slideFrame:paper,windowFrame:window)
        precondition(notice() != nil && bar.contentView?.subviews.first { $0 is NSSlider } === strip)
        ui.showNativeEditing()
        precondition(notice() == nil && !NSApp.isActive)
    }

    static func checkNativeTimeline() throws {
        func steps(_ doc:String = "Deck", slide:Int = 42, clicks:Int = 2, revision:String = "A",
                   anchor:Int = 1, effects:Int = 5) throws -> NativeSteps {
            let line = ["STEPS",doc,String(slide),String(clicks),revision,String(anchor),"",String(effects)].joined(separator:"\t")
            guard case .editing(let value) = NativeStepStatus.parse(line) else { throw HostError("Invalid fixture") }
            return value
        }
        let before = try steps()
        let retimed = try steps(clicks:1,revision:"B",anchor:-2)
        precondition(before.effects == 5 && before.lastClick == 2 && before.watchedClick == 1)
        precondition(!before.matches(retimed) && retimed.watchedClick == -2)
        precondition(NativeStepStatus.parse("SHOW") == .showing && NativeStepStatus.parse("IDLE") == .idle)
        for invalid in ["STEPS", "STEPS\tD\t42\t2\tA\t3\t\t3", "STEPS\tD\t42\t2\tA\t0\t\t1"] {
            precondition(NativeStepStatus.parse(invalid) == nil)
        }
        var hint = EffectCountHint()
        precondition(!hint.needsRefresh(observed:5,steps:before))
        precondition(!hint.needsRefresh(observed:6,steps:before))
        // Different slides/revisions cannot complete each other's pending sample.
        let other = try steps(slide:43)
        precondition(!hint.needsRefresh(observed:6,steps:other))
        precondition(!hint.needsRefresh(observed:6,steps:before))
        precondition(hint.needsRefresh(observed:6,steps:before))
        precondition(!hint.needsRefresh(observed:6,steps:before))
        hint.retry()
        precondition(hint.needsRefresh(observed:6,steps:before))
        let after = try steps(revision:"C",effects:6)
        precondition(!hint.needsRefresh(observed:6,steps:after))
        func code(_ x:String) -> UInt32 { x.utf8.reduce(0){ ($0 << 8) | UInt32($1) } }
        let counts: [(PowerPointCall.Collection,String,[String])] = [
            (.effects,"PPfx",["tMSQ","pSTL","pSLD","pVEW","AAWn"]),
            (.shapes,"pShp",["pSLD","pVEW","AAWn"])
        ]
        for (collection,element,path) in counts {
            let event = try PowerPointCall.countEvent(collection,processIdentifier:getpid())
            precondition(event.eventClass == code("core") && event.eventID == code("cnte"))
            precondition(event.paramDescriptor(forKeyword:code("kocl"))?.typeCodeValue == code(element))
            var container = event.paramDescriptor(forKeyword:code("----"))
            for expected in path {
                let record = container?.coerce(toDescriptorType:code("reco"))
                precondition(record?.forKeyword(code("seld"))?.typeCodeValue == code(expected))
                container = record?.forKeyword(code("from"))
            }
        }
        print("PASS native click grouping, same-count revisions, slide-scoped count debounce and standard count-only Apple event")
    }

}
