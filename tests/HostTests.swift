import AppKit
import Foundation

@main struct HostTests {
    static func checkExportPDF() throws {
        let fm = FileManager.default
        let session = fm.temporaryDirectory.appendingPathComponent(UUID().uuidString,isDirectory:true)
        try fm.createDirectory(at:session,withIntermediateDirectories:false)
        defer { try? fm.removeItem(at:session) }
        let child = session.appendingPathComponent("PPTimeline-PDF-test")
        try fm.createDirectory(at:child,withIntermediateDirectories:false)
        let bytes = Data("%PDF-1.7\n".utf8)
        let shape = child.appendingPathComponent("states.pdf")
        try bytes.write(to:shape)
        let document = "/Users/Presenter/Route α.pptx"
        let bridge = PowerPointBridge(folder:session) { name,args,_ in
            precondition(name == "TLExportPDFForMac" && args == [session.path,document])
            try "OK\tPPTimeline-PDF-test\t8\tIncluded hidden slides: 1.\nSlide 4: artwork approximated.".write(
                to:session.appendingPathComponent("pdf-result.tsv"),atomically:true,encoding:.utf8)
            return 1
        }
        let pdf = try bridge.exportPDF(document:document)
        precondition(pdf.pages == 8 && pdf.warnings.contains("Slide 4") && pdf.url == shape)
        let destination = session.appendingPathComponent("route.pdf")
        try PDFDestination(destination).publish(pdf)
        let installed = try Data(contentsOf:destination)
        precondition(installed == bytes)
        try Data("previous".utf8).write(to:destination)
        try PDFDestination(destination).publish(pdf)
        let replaced = try Data(contentsOf:destination)
        precondition(replaced == bytes)
        let stale = try PDFDestination(destination)
        let newer = Data("other edit".utf8)
        try newer.write(to:destination,options:.atomic)
        do { try stale.publish(pdf); preconditionFailure("Replaced an updated destination") } catch is HostError {}
        let kept = try Data(contentsOf:destination)
        precondition(kept == newer)
        do {
            _ = try StatePDF.read(record:"OK\tPPTimeline-PDF-../outside\t1\t",in:session,status:1)
            preconditionFailure("Accepted an arbitrary output path")
        } catch is HostError {}
        pdf.discard()
        precondition(!fm.fileExists(atPath:child.path))
        print("PASS PDF export identity, hidden-slide warnings, new and replacement publication, changed-file guard and cleanup")
    }

    static func main() throws {
        try checkExportPDF()
        checkScopedDeleteKeys()
        checkLocalSelectionResponder()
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
                      "SHAPE\t1\t20\t100\t200\t20\t30\t0\tCaption\t0\tCaption-legacy",
                      "NOTICE\t19\tUnknown state",
                      "NOTICE\t1\tSee Slide Show for playback."].joined(separator:"\r\n")
        try record.write(to:path.appendingPathComponent("scene.tsv"), atomically:true, encoding:.utf8)
        let scene = try SceneFormat.read(at:path)
        precondition(scene.token == "A7" && scene.states.count == 2 && scene.states[1].items[0].key == "20")
        precondition(scene.states[0].items[0].name == "Packet α" && scene.states[0].items[0].movable)
        precondition(scene.states[1].items[1].rect.minX == 300 && !scene.states[1].items[0].movable)
        precondition(scene.states[0].items[0].logicalKey == nil && scene.states[1].items[0].logicalKey == "Caption-legacy")
        precondition(scene.states[0].notice == nil && scene.states[1].notice ==
            "The caption uses its original formatting. See Slide Show for playback.")
        precondition(scene.nativeOutline(lastClick:2).states.allSatisfy { $0.notice == nil })
        try checkPreviewNotice(scene)
        let geo = "GEOM\t/path/to/deck.pptx\t257\t100\t25\t1600\t900\t461\t192\t1133\t638"
        try geo.write(to:path.appendingPathComponent("geometry.tsv"), atomically:true, encoding:.utf8)
        let g = try HostGeometry.read(at:path)
        try checkAuthoringBridge(scene,folder:path,key:g.key)
        try checkReleasedWatch(scene,folder:path,geometry:g)
        let frames = g.frames(slideSize:scene.size)
        precondition(frames.backdrop == nil)
        precondition(frames.window.contains(frames.paper))
        let bad = HostGeometry(document:"deck",slide:"5",window:g.window,paper:CGRect(x:-500,y:-600,width:2000,height:1000))
        let fallback = bad.frames(slideSize:scene.size)
        precondition(fallback.backdrop!.contains(fallback.paper))
        try FileManager.default.removeItem(at:path.appendingPathComponent("state-1.png"))
        do { _ = try SceneFormat.read(at:path); preconditionFailure("Missing native preview should fail") } catch {}
        print("PASS UTF-8 scene, front-to-back hit testing, snapshot requirement, screen coordinates and opaque fallback.")
    }

    static func checkLocalSelectionResponder() {
        let responder = StateSelectionResponder(frame:.zero)
        var cancelled = 0, commands:[String] = []
        responder.onEscape = { cancelled += 1 }
        responder.onCommand = { commands.append($0 + $1) }
        func key(_ code: UInt16, _ chars: String, _ flags: NSEvent.ModifierFlags = [], repeatKey: Bool = false) -> NSEvent {
            NSEvent.keyEvent(with:.keyDown,location:.zero,modifierFlags:flags,timestamp:0,
                windowNumber:0,context:nil,characters:chars,charactersIgnoringModifiers:chars,
                isARepeat:repeatKey,keyCode:code)!
        }
        responder.keyDown(with:key(51,"\u{7f}"))
        responder.keyDown(with:key(51,"\u{7f}",repeatKey:true))
        responder.keyDown(with:key(117,"\u{f728}",.function))
        responder.keyDown(with:key(51,"\u{7f}",.option))
        responder.keyDown(with:key(53,"\u{1b}"))
        precondition(commands == ["backspace","forwardDelete"] && cancelled == 1)
        precondition(responder.performKeyEquivalent(with:key(117,"\u{f728}",.function)) && commands.last == "forwardDelete")
        commands.removeAll()
        precondition(responder.performKeyEquivalent(with:key(51,"\u{7f}",.command)))
        for binding in [(9,"v"),(8,"c"),(7,"x"),(6,"z")] {
            precondition(responder.performKeyEquivalent(with:key(UInt16(binding.0),binding.1,.command)))
        }
        responder.insertText(NSAttributedString(string:"héllo"),replacementRange:NSRange(location:NSNotFound,length:0))
        responder.insertText("!",replacementRange:NSRange(location:NSNotFound,length:0))
        responder.keyDown(with:key(51,"\u{7f}"))
        responder.flushText()
        precondition(commands == ["paste","copy","cut","undo","typehéllo"])
        responder.keyDown(with:key(9,"",.command))
        precondition(commands.last == "paste")
        precondition(responder.performKeyEquivalent(with:key(8,"ב",.command)) && commands.last == "copy")
        precondition(!responder.performKeyEquivalent(with:key(55,"",.command)))
        precondition(responder.performKeyEquivalent(with:key(3,"f",.command)) && commands.last == "unsupported")
        print("PASS local state keyboard responder: plain Delete, no repeats, paste, copy, scoped cut, and committed Unicode text")
    }

    static func checkScopedDeleteKeys() {
        for code:Int64 in [51,117] {
            var filter = DeleteKeyFilter()
            let flags:CGEventFlags = code == 117 ? [.maskSecondaryFn] : []
            precondition(filter.route(.keyDown,code:code,flags:flags,valid:{true}) == .suppress)
            precondition(filter.route(.keyDown,code:code,flags:flags,repeating:true,valid:{false}) == .suppress)
            precondition(filter.route(.keyUp,code:code,flags:flags,valid:{false}) == .choose)
            precondition(filter.route(.keyDown,code:code,flags:flags,valid:{false}) == .suppress)
            precondition(filter.route(.keyUp,code:code,flags:flags,valid:{false}) == .suppress)
        }
        for modifier:CGEventFlags in [.maskShift,.maskCommand,.maskAlternate,.maskControl] {
            var filter = DeleteKeyFilter()
            precondition(filter.route(.keyDown,code:51,flags:modifier,valid:{true}) == .suppress)
            precondition(filter.route(.keyUp,code:51,valid:{true}) == .suppress)
            precondition(filter.route(.keyDown,code:51,valid:{true}) == .suppress)
            precondition(filter.route(.keyUp,code:51,valid:{true}) == .choose)
        }
        var cut = DeleteKeyFilter()
        precondition(cut.route(.keyDown,code:7,flags:.maskCommand,valid:{true}) == .suppress)
        precondition(cut.route(.keyUp,code:7,valid:{true}) == .cut)
        for event in [CGEventType.leftMouseDown,.rightMouseDown,.otherMouseDown,.keyDown] {
            var filter = DeleteKeyFilter()
            precondition(filter.route(event,code:9,valid:{true}) == .cancel)
            precondition(filter.route(.keyDown,code:51,valid:{true}) == .pass)
        }
        var caret = DeleteKeyFilter()
        precondition(caret.route(.keyDown,code:51,valid:{false}) == .cancel)
        var changed = DeleteKeyFilter()
        precondition(changed.route(.keyDown,code:51,valid:{true}) == .suppress)
        changed.armed = false
        precondition(changed.route(.keyUp,code:51,valid:{false}) == .suppress)
        print("PASS selected-object Delete scope, native typing and paste pass-through, held-key suppression and stale context")
    }

    static func checkReleasedWatch(_ scene:TimelineScene,folder:URL,geometry:HostGeometry) throws {
        let status = folder.appendingPathComponent("live-steps.tsv")
        let marker = folder.appendingPathComponent("insert-navigated")
        func publish(_ state:Int, key:String) throws {
            try "STEPS\t\(key)\t1\tABC\t\(state)\t\t2".write(to:status,atomically:true,encoding:.utf8)
        }
        var calls:[String] = [], attempts = 0, recover = true, key = geometry.key
        let bridge = PowerPointBridge(folder:folder) { name,_,_ in
            calls.append(name)
            if name == "TLBeginInsert" {
                attempts += 1
                try publish(attempts == 2 && recover ? 1 : -1,key:key)
            }
            return 1
        }
        try "1".write(to:marker,atomically:true,encoding:.utf8)
        let frame = try bridge.armedFrame(scene:scene,state:1,entrance:1,geometry:geometry)
        precondition(frame.state == 1 && frame.steps.key == key && !bridge.watchEnded(on:key))
        precondition(calls == ["TLBeginInsert","TLLiveSteps","TLStatus","TLBeginInsert"])
        calls.removeAll()
        _ = try bridge.finishInsertion()
        precondition(calls == ["TLFinishInsert"]) // A stale navigation marker cannot bypass finish.
        attempts = 0
        recover = false
        do {
            _ = try bridge.armedFrame(scene:scene,state:1,entrance:1,geometry:geometry)
            preconditionFailure("An unconfirmed watch exposed a numbered edit surface")
        } catch is HostError {}
        precondition(attempts == 2 && bridge.watchEnded(on:key))
        key = "Other.pptx\t42"
        attempts = 0
        calls.removeAll()
        do {
            _ = try bridge.armedFrame(scene:scene,state:1,entrance:1,geometry:geometry)
            preconditionFailure("The editor re-armed a click on another document")
        } catch is HostError {}
        precondition(attempts == 1 && calls == ["TLBeginInsert","TLLiveSteps"])
        print("PASS verified native attachment, bounded same-slide recovery, wrong-slide protection and stale marker settlement.")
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
        try bridge.selectObject(scene:scene,state:0,item:item,forRibbon:true)
        precondition(calls.last == "TLSelectObject" && latestArgs == [folder.path,scene.token,"0",item.key,"ribbon"])
        bridge.releaseRibbonSelection(token:scene.token,state:0,id:item.key)
        precondition(calls.last == "TLReleaseRibbonSelection" && latestArgs == [folder.path,scene.token,"0",item.key])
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
        precondition(!update.hasCompletedNativeEdit && update.remainingQuietTime(keyAge:0.3,mouseUpAge:0.2) > 0)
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
        precondition(update.hasCompletedNativeEdit && update.remainingQuietTime(keyAge:0.3,mouseUpAge:0.2) == 0)
        precondition(update.remainingQuietTime(keyAge:0.01,mouseUpAge:0.01) > 0)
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
        precondition(caret.claim(armed:true,keyAge:8,eventCount:45,clickAge:0.4,clickCount:45))
        precondition(!caret.claim(armed:true,keyAge:8,eventCount:45,clickAge:0.9,clickCount:45))
        caret.retry()
        precondition(caret.claim(armed:true,keyAge:8,eventCount:45,clickAge:1,clickCount:45))
        // A slow native dialog can outlast the recent-key window, leaving an
        // unreported caret exit which still needs one check after it closes.
        precondition(caret.claim(armed:true,keyAge:20,eventCount:46,clickAge:12,clickCount:46,editingText:true))
        precondition(!caret.claim(armed:true,keyAge:22,eventCount:46,clickAge:14,clickCount:46,editingText:true))
        print("PASS ordinary selection, temporary native editing, coalesced settle and same-state retry.")
    }

    static func checkPreviewNotice(_ scene: TimelineScene) throws {
        // Keep the test palette invisible and slide panels outside all displays.
        NSApplication.shared.setActivationPolicy(.prohibited)
        let ui = TimelineUI()
        let panels = Mirror(reflecting:ui).children.compactMap { $0.value as? NSPanel }
        precondition(panels.count == 3)
        for panel in panels {
            precondition(panel.collectionBehavior.contains([.canJoinAllSpaces, .fullScreenAuxiliary]))
            if #available(macOS 13.0, *) {
                precondition(panel.collectionBehavior.contains(.canJoinAllApplications))
                precondition(panel.collectionBehavior.intersection([.primary,.auxiliary]).isEmpty)
            }
        }
        guard let bar = panels.first(where:{ $0.title == "PPTimeline" }),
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
