import AppKit
import Foundation
import CryptoKit

struct TimelineItem {
    let key: String
    let name: String
    let rect: CGRect
    let movable: Bool
    let image: NSImage?
}

struct TimelineState {
    let index: Int
    let title: String
    let image: NSImage?
    let items: [TimelineItem]
    var notice: String? = nil
}

struct TimelineScene {
    let token: String
    let size: CGSize
    let master: NSImage?
    let states: [TimelineState]
    let background: NSColor
    let backgroundImage: NSImage?
}

// A metadata-only snapshot from the native animation sequence. A click is a
// page-click trigger; effects running With Previous or After Previous share it.
struct NativeSteps: Equatable {
    let key: String
    let lastClick: Int
    let revision: String
    let watchedClick: Int
    let reason: String
    let effects: Int

    func matches(_ other: NativeSteps?) -> Bool {
        key == other?.key && revision == other?.revision && lastClick == other?.lastClick
    }
}

enum NativeStepStatus: Equatable {
    case editing(NativeSteps)
    case idle
    case showing

    static func parse(_ line: String) -> NativeStepStatus? {
        if line == "IDLE" { return .idle }
        if line == "SHOW" { return .showing }
        let fields = line.split(separator:"\t",omittingEmptySubsequences:false)
        guard fields.count == 8, fields[0] == "STEPS", !fields[1].isEmpty, !fields[2].isEmpty,
              !fields[4].isEmpty, let count = Int(fields[3]), (0...10000).contains(count),
              let watched = Int(fields[5]), (-2...count).contains(watched),
              let effects = Int(fields[7]), effects >= count else { return nil }
        return .editing(NativeSteps(key:String(fields[1])+"\t"+String(fields[2]),lastClick:count,
                                    revision:String(fields[4]),watchedClick:watched,reason:String(fields[6]),effects:effects))
    }
}

// PowerPoint leaves the settled marker in place until the preview is refreshed.
// An edit can begin and end between two directory notifications.
struct PreviewUpdate {
    enum NativeEdit { case text, placedShapes }
    private enum Signal { case none, active, placedShapes, settled }
    private var signal = Signal.none
    private(set) var needed = false
    private(set) var needsArtwork = false
    private var failed = false
    var canRestore: Bool { needed && !failed && signal != .active }
    var editing: Bool { signal == .active }

    mutating func observe(edit:NativeEdit?, settled:Bool) {
        let next: Signal
        switch edit {
        case .text: next = .active
        case .placedShapes: next = .placedShapes
        case nil: next = settled ? .settled : .none
        }
        if (next == .settled || next == .placedShapes) && next != signal { invalidate() }
        signal = next
    }

    mutating func windowResized() { needed = true; failed = false }
    mutating func invalidate() { needed = true; needsArtwork = true; failed = false }
    mutating func markFailed() { failed = true }
}

struct NativeCaretActivity {
    private var checkedEvent: UInt32?

    mutating func claim(armed:Bool,keyAge:TimeInterval,eventCount:UInt32) -> Bool {
        guard armed, (0...2).contains(keyAge), checkedEvent != eventCount else { return false }
        checkedEvent = eventCount
        return true
    }
}

// Require two matching native counts for the same revision. Until the exact
// metadata arrives this never uses an effect count as the number of clicks.
struct EffectCountHint {
    private struct Difference: Equatable {
        let key: String
        let revision: String
        let oldCount: Int
        let newCount: Int
    }
    private var pending: Difference?
    private var requested: Difference?

    mutating func needsRefresh(observed: Int, steps: NativeSteps) -> Bool {
        guard observed != steps.effects else {
            pending = nil
            requested = nil
            return false
        }
        let difference = Difference(key:steps.key,revision:steps.revision,oldCount:steps.effects,newCount:observed)
        guard difference == pending else { pending = difference; return false }
        guard difference != requested else { return false }
        requested = difference
        return true
    }

    mutating func retry() { requested = nil }
}

struct HostError: LocalizedError {
    let message: String
    var errorDescription: String? { message }
    init(_ message: String) { self.message = message }
}

private func readUTF8(_ url: URL) throws -> String {
    let bytes = try Data(contentsOf: url)
    guard let string = String(data: bytes, encoding: .utf8) else {
        throw HostError("PowerPoint returned unreadable timeline data.")
    }
    return string.trimmingCharacters(in: CharacterSet(charactersIn: "\u{feff}\r\n"))
}

private func finite(_ string: Substring) throws -> Double {
    guard let n = Double(string), n.isFinite, abs(n) < 100_000_000 else {
        throw HostError("PowerPoint returned an invalid coordinate.")
    }
    return n
}

private func loadImage(_ url: URL) -> NSImage? {
    // Read bytes now. PowerPoint overwrites preview files when the scene changes.
    guard let data = try? Data(contentsOf: url), let image = NSImage(data: data),
          image.size.width > 0, image.size.height > 0 else { return nil }
    return image
}

enum SceneFormat {
    static func read(at folder: URL) throws -> TimelineScene {
        let lines = try readUTF8(folder.appendingPathComponent("scene.tsv")).split(whereSeparator: \.isNewline)
        guard let first = lines.first else { throw HostError("No timeline arrived from PowerPoint.") }
        let header = first.split(separator: "\t", omittingEmptySubsequences: false)
        guard header.count >= 7, header[0] == "SCENE", !header[1].isEmpty,
              let last = Int(header[4]), (0...10000).contains(last) else {
            if first.hasPrefix("ERROR\t") { throw HostError(String(first.dropFirst(6))) }
            throw HostError("The slide data does not match this version of PPTimeline.")
        }
        let size = CGSize(width: try finite(header[2]), height: try finite(header[3]))
        guard size.width > 0, size.height > 0 else { throw HostError("The slide size is invalid.") }
        var items = Array(repeating: [(z: Int, item: TimelineItem)](), count: last + 1)
        var notices = [Int:[String]]()
        var spriteCache: [Int:NSImage] = [:]
        var missingSprites = Set<Int>()
        for line in lines.dropFirst() {
            let f = line.split(separator: "\t", omittingEmptySubsequences: false)
            if f.first == "NOTICE" {
                if f.count == 3, let index = Int(f[1]), (0...last).contains(index), !f[2].isEmpty {
                    notices[index, default:[]].append(String(f[2]))
                }
                continue
            }
            guard f.first == "SHAPE" else { continue }
            guard f.count == 10, let state = Int(f[1]), (0...last).contains(state),
                  let id = Int(f[2]), id > 0, let z = Int(f[7]) else {
                throw HostError("PowerPoint returned an incomplete object record.")
            }
            let r = CGRect(x: try finite(f[3]), y: try finite(f[4]), width: try finite(f[5]), height: try finite(f[6]))
            if spriteCache[id] == nil, !missingSprites.contains(id) {
                if let image = loadImage(folder.appendingPathComponent("shape-\(id).png")) {
                    spriteCache[id] = image
                } else {
                    missingSprites.insert(id)
                }
            }
            let item = TimelineItem(key: String(id), name: String(f[8]), rect: r,
                                    movable: ["1", "true", "yes"].contains(f[9].lowercased()), image: spriteCache[id])
            items[state].append((z,item))
        }
        let states = try (0...last).map { index -> TimelineState in
            guard let image = loadImage(folder.appendingPathComponent("state-\(index).png")) else {
                throw HostError("PowerPoint could not render state \(index). Return to the slide and reopen Timeline.")
            }
            return TimelineState(index: index, title: index == 0 ? "Start" : "After click \(index)",
                                 image: image, items: items[index].sorted { $0.z < $1.z }.map(\.item),
                                 notice: notices[index]?.joined(separator:" "))
        }
        let rgb = UInt32(header[6].trimmingCharacters(in: CharacterSet(charactersIn: "#")), radix: 16) ?? 0xffffff
        let color = NSColor(srgbRed: CGFloat((rgb >> 16) & 255)/255, green: CGFloat((rgb >> 8) & 255)/255,
                            blue: CGFloat(rgb & 255)/255, alpha: 1)
        return TimelineScene(token: String(header[1]), size: size, master: loadImage(folder.appendingPathComponent("master.png")),
                             states: states, background: color, backgroundImage: loadImage(folder.appendingPathComponent("background.png")))
    }
}

struct HostGeometry: Equatable {
    let document: String
    let slide: String
    let window: CGRect
    let paper: CGRect
    var shapeCount: Int? = nil
    var key: String { document + "\t" + slide }

    static func read(at folder: URL) throws -> HostGeometry {
        let s = try readUTF8(folder.appendingPathComponent("geometry.tsv")).split(separator: "\t", omittingEmptySubsequences: false)
        guard s.count >= 11, s[0] == "GEOM", !s[1].isEmpty, !s[2].isEmpty else {
            throw HostError("Open a slide in PowerPoint's Normal view.")
        }
        let v = try s[3...10].map { try finite($0) }
        guard v[2] >= 100, v[3] >= 80 else { throw HostError("PowerPoint's document window is minimized.") }
        return HostGeometry(document: String(s[1]), slide: String(s[2]),
                            window: CGRect(x:v[0], y:v[1], width:v[2], height:v[3]),
                            paper: CGRect(x:v[4], y:v[5], width:v[6], height:v[7]),
                            shapeCount: s.count > 11 ? Int(s[11]) : nil)
    }

    /// PowerPoint uses top-left origin screen points; AppKit uses bottom-left origin.
    func frames(slideSize: CGSize) -> (window: CGRect, paper: CGRect, backdrop: CGRect?) {
        let screenTop = NSScreen.screens.first?.frame.maxY ?? window.maxY
        func flip(_ rect: CGRect) -> CGRect {
            CGRect(x: rect.minX, y: screenTop - rect.maxY, width:rect.width, height:rect.height)
        }
        let win = flip(window)
        let ratio = slideSize.width / max(1, slideSize.height)
        let paperRatio = paper.width / max(1, paper.height)
        let paperIsInside = window.insetBy(dx:-4,dy:-4).contains(paper)
        if paper.width >= 48, paper.height >= 30, abs(paperRatio / ratio - 1) < 0.05, paperIsInside {
            return (win, flip(paper), nil)
        }
        // Highly zoomed/clipped slides may have a rectangle outside the document window.
        // In this case show the whole selected state on an opaque edit surface.
        let top = min(112, window.height * 0.20)
        let canvas = CGRect(x:win.minX+1, y:win.minY+24, width:max(1,win.width-2), height:max(1,win.height-top-24))
        let scale = max(0.01, min((canvas.width-20)/slideSize.width,(canvas.height-20)/slideSize.height))
        let size = CGSize(width:slideSize.width*scale,height:slideSize.height*scale)
        let fitted = CGRect(x:canvas.midX-size.width/2,y:canvas.midY-size.height/2,width:size.width,height:size.height)
        return (win, fitted, canvas)
    }
}

/// Window bounds are supplied by WindowServer. Reading them never invokes PowerPoint or VBA.
struct PowerPointWindow: Equatable {
    let id: Int
    let frame: CGRect

    static func visible(for app: NSRunningApplication, attachedTo id: Int?) -> PowerPointWindow? {
        guard let list = CGWindowListCopyWindowInfo([.optionOnScreenOnly,.excludeDesktopElements], kCGNullWindowID)
                as? [[String:Any]] else { return nil }
        let screens = NSScreen.screens
        let top = screens.first?.frame.maxY ?? 0
        let displays = screens.map { CGRect(x:$0.frame.minX,y:top-$0.frame.maxY,width:$0.frame.width,height:$0.frame.height) }
        return document(in:list,pid:app.processIdentifier,attachedTo:id,displays:displays,screenTop:top)
    }

    static func document(in list:[[String:Any]], pid:pid_t, attachedTo attached:Int?,
                         displays:[CGRect], screenTop:CGFloat) -> PowerPointWindow? {
        let owned = list.filter { $0[kCGWindowOwnerPID as String] as? Int == Int(pid) }
        let previousIsOnScreen = attached.map { id in
            owned.contains { $0[kCGWindowNumber as String] as? Int == id }
        } ?? false
        for window in owned {
            guard let id = window[kCGWindowNumber as String] as? Int,
                  let level = window[kCGWindowLayer as String] as? Int,
                  let bounds = window[kCGWindowBounds as String] as? [String:Any],
                  let rect = CGRect(dictionaryRepresentation:bounds as CFDictionary),
                  rect.width >= 180, rect.height >= 100 else { continue }
            let fillsDisplay = displays.contains { rect.insetBy(dx:-2,dy:-2).contains($0) }
            if level >= NSWindow.Level.modalPanel.rawValue || (level > 0 && fillsDisplay) { return nil }
            guard level == NSWindow.Level.normal.rawValue else { continue }
            let name = (window[kCGWindowName as String] as? String)?.lowercased() ?? ""
            if name.contains("slide show") || name.contains("slideshow") || name.contains("presenter view") { return nil }
            // A presentation, native sheet or second document may cover the attached
            // editor. Never float over that new surface. Opening Timeline explicitly
            // reattaches it. A closed/minimized editor permits a new normal document.
            if previousIsOnScreen && id != attached { return nil }
            // An editor already in macOS full screen is a valid initial window.
            // A new full-screen surface covering an attached editor may be a show.
            if fillsDisplay, let attached, id != attached { return nil }
            guard rect.width >= 240, rect.height >= 160 else { return nil }
            return PowerPointWindow(id:id,frame:CGRect(x:rect.minX,y:screenTop-rect.maxY,
                                                      width:rect.width,height:rect.height))
        }
        return nil
    }
}

// PowerPoint exposes the active Ribbon Text Box tool as a checked checkbox.
// Do not infer a placement tool from an Insert tab, gallery, or an arrow cursor.
private func ribbonTextBoxIsArmed(at point:CGPoint,pid:pid_t) -> Bool {
    let app = AXUIElementCreateApplication(pid)
    AXUIElementSetMessagingTimeout(app,0.12)
    var hit: AXUIElement?
    guard AXUIElementCopyElementAtPosition(app,Float(point.x),Float(point.y),&hit) == .success,
          let hit else { return false }
    func value(_ field:String) -> CFTypeRef? {
        var result: CFTypeRef?
        guard AXUIElementCopyAttributeValue(hit,field as CFString,&result) == .success else { return nil }
        return result
    }
    guard value(kAXRoleAttribute) as? String == kAXCheckBoxRole,
          value(kAXTitleAttribute) as? String == "Text Box",
          (value(kAXEnabledAttribute) as? NSNumber)?.boolValue == true else { return false }
    return (value(kAXValueAttribute) as? NSNumber)?.boolValue == true
}

private func fourCC(_ value: String) -> UInt32 {
    return value.utf8.reduce(0) { ($0 << 8) | UInt32($1) }
}

enum PowerPointCall {
    static let bundle = "com.microsoft.Powerpoint"
    enum Collection { case effects, shapes }
    // Count native elements without invoking a macro on the editor's input stack.
    static func countEvent(_ collection:Collection,processIdentifier:pid_t) throws -> NSAppleEventDescriptor {
        var container = NSAppleEventDescriptor.null()
        let path = collection == .shapes ? ["AAWn","pVEW","pSLD"] : ["AAWn","pVEW","pSLD","pSTL","tMSQ"]
        for property in path {
            let record = NSAppleEventDescriptor.record()
            record.setDescriptor(NSAppleEventDescriptor(typeCode:fourCC("prop")),forKeyword:fourCC("want"))
            record.setDescriptor(NSAppleEventDescriptor(enumCode:fourCC("prop")),forKeyword:fourCC("form"))
            record.setDescriptor(NSAppleEventDescriptor(typeCode:fourCC(property)),forKeyword:fourCC("seld"))
            record.setDescriptor(container,forKeyword:fourCC("from"))
            guard let specifier = record.coerce(toDescriptorType:fourCC("obj ")) else {
                throw HostError("Could not read the animation sequence.")
            }
            container = specifier
        }
        let event = NSAppleEventDescriptor(eventClass:fourCC("core"),eventID:fourCC("cnte"),
            targetDescriptor:NSAppleEventDescriptor(processIdentifier:processIdentifier),returnID:-1,transactionID:0)
        event.setParam(container,forKeyword:fourCC("----"))
        event.setParam(NSAppleEventDescriptor(typeCode:fourCC(collection == .shapes ? "pShp" : "PPfx")),forKeyword:fourCC("kocl"))
        return event
    }

    static func count(_ collection:Collection,processIdentifier:pid_t) throws -> Int {
        let event = try countEvent(collection,processIdentifier:processIdentifier)
        let reply = try event.sendEvent(options:[.waitForReply,.neverInteract],timeout:0.8)
        guard (reply.paramDescriptor(forKeyword:fourCC("errn"))?.int32Value ?? 0) == 0,
              let value = reply.paramDescriptor(forKeyword:fourCC("----")),
              let integer = value.coerce(toDescriptorType:fourCC("long")), integer.int32Value >= 0 else {
            throw HostError("PowerPoint could not count the active slide’s objects or effects.")
        }
        return Int(integer.int32Value)
    }
    /// PowerPoint's scripting dictionary defines sPPT/rVbM with Str# and tpAE parameters.
    /// Structured values keep file paths and user text out of executable AppleScript.
    static func macro(_ name: String, _ args: [String], timeout: TimeInterval,
                      processIdentifier:pid_t? = nil) throws -> Int {
        let target = processIdentifier.map { NSAppleEventDescriptor(processIdentifier:$0) }
            ?? NSAppleEventDescriptor(bundleIdentifier:bundle)
        let event = NSAppleEventDescriptor(eventClass:fourCC("sPPT"), eventID:fourCC("rVbM"),
                                           targetDescriptor:target,
                                           returnID:-1, transactionID:0)
        event.setParam(NSAppleEventDescriptor(string:name), forKeyword:fourCC("Str#"))
        let list = NSAppleEventDescriptor.list()
        for (index, arg) in args.enumerated() { list.insert(NSAppleEventDescriptor(string:arg), at:index+1) }
        event.setParam(list, forKeyword:fourCC("tpAE"))
        let reply = try event.sendEvent(options:[.waitForReply, .neverInteract], timeout:timeout)
        if let code = reply.paramDescriptor(forKeyword:fourCC("errn"))?.int32Value, code != 0 {
            let reason = reply.paramDescriptor(forKeyword:fourCC("errs"))?.stringValue ?? "PowerPoint returned error \(code)."
            throw NSError(domain:NSOSStatusErrorDomain, code:Int(code), userInfo:[NSLocalizedDescriptionKey:reason])
        }
        guard let result = reply.paramDescriptor(forKeyword:fourCC("----")) else {
            throw HostError("PowerPoint did not return a result for \(name).")
        }
        return Int(result.int32Value)
    }
}

enum HostContext {
    case editing(HostGeometry)
    case idle(String)
    case presenting
    case unavailable
}

struct ReadyFrame {
    let scene: TimelineScene
    let geometry: HostGeometry
    let state: Int
    let steps: NativeSteps?
}

final class PowerPointBridge {
    struct EditResult {
        let changed: Bool
        let notice: String?
        static let clean = EditResult(changed:false,notice:nil)
    }

    let folder: URL
    // Owned by the controller's serial PowerPoint queue, including during cancellation.
    private(set) var watching = false
    private let runMacro:(String,[String],TimeInterval) throws -> Int
    init(folder:URL,runMacro:@escaping (String,[String],TimeInterval) throws -> Int) {
        self.folder = folder
        self.runMacro = runMacro
    }
    convenience init(processIdentifier:pid_t? = nil) throws {
        let base = FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Containers/com.microsoft.Powerpoint/Data/tmp", isDirectory:true)
        let folder = base.appendingPathComponent("SlideFlowTimeline-" + UUID().uuidString, isDirectory:true)
        do {
            try FileManager.default.createDirectory(at:folder, withIntermediateDirectories:false, attributes:[.posixPermissions:0o700])
        } catch {
            throw HostError("PPTimeline could not open its temporary folder in PowerPoint. Open PowerPoint once and allow PPTimeline access to its temporary files.")
        }
        self.init(folder:folder) { name,args,timeout in
            try PowerPointCall.macro(name,args,timeout:timeout,processIdentifier:processIdentifier)
        }
    }
    func cleanup() { try? FileManager.default.removeItem(at:folder) }

    private func invoke(_ name:String,timeout:TimeInterval) throws -> Int {
        try runMacro(name,[folder.path],timeout)
    }

    func enableSupport() throws {
        guard let script = Bundle.main.url(forResource:"EnsureSupport",withExtension:"applescript"),
              let addin = Bundle.main.url(forResource:"SlideFlowTimeline",withExtension:"ppam") else {
            throw HostError("The PowerPoint support files are missing from PPTimeline.app. Reinstall the complete app.")
        }
        let officeFolder = FileManager.default.homeDirectoryForCurrentUser
            .appendingPathComponent("Library/Group Containers/UBF8T346G9.Office/User Content.localized/Add-Ins.localized/SlideFlow Timeline",isDirectory:true)
        let installed = officeFolder.appendingPathComponent("SlideFlowTimeline.ppam")
        let support = try Data(contentsOf:addin)
        let changed = (try? Data(contentsOf:installed)) != support
        if changed {
            do {
                try FileManager.default.createDirectory(at:officeFolder,withIntermediateDirectories:true)
                try support.write(to:installed,options:.atomic)
            } catch {
                throw HostError("PPTimeline could not install its add-in in the Office Add-Ins folder. Allow file access and reopen Timeline. \(error.localizedDescription)")
            }
        }
        let digest = SHA256.hash(data:support).map { String(format:"%02x",$0) }.joined()
        let versionKey = "LoadedPowerPointSupportSHA256"
        // Remember only a confirmed load. An interrupted or denied update is retried.
        let reload = changed || UserDefaults.standard.string(forKey:versionKey) != digest
        let process = Process(), errors = Pipe()
        process.executableURL = URL(fileURLWithPath:"/usr/bin/osascript")
        process.arguments = [script.path,installed.path,reload ? "reload" : "enable"]
        process.standardOutput = FileHandle.nullDevice
        process.standardError = errors
        let done = DispatchSemaphore(value:0)
        process.terminationHandler = { _ in done.signal() }
        try process.run()
        if done.wait(timeout:.now()+42) == .timedOut {
            if process.isRunning { process.terminate() }
            throw HostError("Finish the PowerPoint add-in permission prompt, then reopen Timeline.")
        }
        guard process.terminationStatus == 0 else {
            let output = String(decoding:errors.fileHandleForReading.readDataToEndOfFile(),as:UTF8.self)
            if output.contains("-1743") {
                throw HostError("Allow PPTimeline to control Microsoft PowerPoint in System Settings → Privacy & Security → Automation, then reopen Timeline.")
            }
            throw HostError("PowerPoint could not load SlideFlowTimeline.ppam. Open Tools → PowerPoint Add-ins and load that file, then reopen Timeline. " + output.trimmingCharacters(in:.whitespacesAndNewlines))
        }
        UserDefaults.standard.set(digest,forKey:versionKey)
    }

    func context() throws -> HostContext {
        let status = try invoke("TLStatus",timeout:1.7)
        if status == 1 { return .editing(try HostGeometry.read(at:folder)) }
        guard status == 0 else {
            throw HostError("PowerPoint could not run the Timeline add-in (code \(status)). Open Tools → PowerPoint Add-ins and enable SlideFlowTimeline.")
        }
        guard let marker = try? readUTF8(folder.appendingPathComponent("geometry.tsv")) else { return .unavailable }
        if marker == "SHOW" { return .presenting }
        if marker == "IDLE" || marker.hasPrefix("IDLE\t") {
            let fields = marker.split(separator:"\t",maxSplits:1,omittingEmptySubsequences:false)
            let text = fields.count > 1 && !fields[1].isEmpty ? String(fields[1]) : "Open a slide in PowerPoint’s Normal view."
            return .idle(text)
        }
        return .unavailable
    }
    func geometry() throws -> HostGeometry? {
        if case .editing(let geometry) = try context() { return geometry }
        return nil
    }
    func scene() throws -> TimelineScene {
        guard try invoke("TLLoad",timeout:80) == 1 else {
            throw HostError(failureText("This slide could not be opened in Timeline."))
        }
        return try SceneFormat.read(at:folder)
    }
    func sceneAfterMove(state:Int,item:TimelineItem,target:CGPoint) throws -> TimelineScene {
        let refreshed = try scene()
        guard refreshed.states.indices.contains(state),
              let moved = refreshed.states[state].items.first(where:{ $0.key == item.key }),
              abs(moved.rect.minX - target.x) <= 0.05, abs(moved.rect.minY - target.y) <= 0.05 else {
            throw HostError("PowerPoint reported a different endpoint for \(item.name). Check its position at this click.")
        }
        return refreshed
    }
    func selectObject(scene:TimelineScene,state:Int,item:TimelineItem?) throws {
        guard watching else { throw HostError("Choose a timeline state to select its object in PowerPoint.") }
        guard try runMacro("TLSelectObject",[folder.path,scene.token,String(state),item?.key ?? "0"],5) == 1 else {
            throw HostError(failureText("PowerPoint could not select this object."))
        }
    }
    func move(scene: TimelineScene, state: Int, item: TimelineItem, target: CGPoint, style:String = "path") throws {
        let values = [item.rect.minX,item.rect.minY,target.x,target.y].map {
            String(format:"%.5f",locale:Locale(identifier:"en_US_POSIX"),Double($0))
        }
        let payload = ([scene.token,String(state),item.key] + values + [style]).joined(separator:"\t")
        try payload.write(to:folder.appendingPathComponent("request.tsv"),atomically:true,encoding:.utf8)
        guard try invoke("TLCommit",timeout:12) == 1 else {
            throw HostError(failureText("The object changed in PowerPoint. Reopen the timeline to use its current position."))
        }
    }
    func append(scene: TimelineScene) throws {
        try scene.token.write(to:folder.appendingPathComponent("request.tsv"),atomically:true,encoding:.utf8)
        guard try invoke("TLAppendBridge",timeout:20) == 1 else {
            throw HostError(failureText("PowerPoint could not add a state."))
        }
    }
    func author(scene:TimelineScene,state:Int,item:TimelineItem,kind:String,preset:Int) throws {
        let payload = [scene.token,String(state),item.key,kind,String(preset)].joined(separator:"\t")
        try payload.write(to:folder.appendingPathComponent("request.tsv"),atomically:true,encoding:.utf8)
        guard try invoke("TLAuthorBridge",timeout:15) == 1 else {
            throw HostError(failureText("PowerPoint could not apply this animation."))
        }
    }

    func updateEntrance(_ preset:Int) throws {
        guard watching else { return }
        guard try runMacro("TLUpdateEntrance",[folder.path,String(preset)],3) == 1 else {
            throw HostError("The active timeline state changed.")
        }
    }
    func startNativeSteps() throws {
        guard try invoke("TLLiveSteps",timeout:5) == 1 else {
            throw HostError(failureText("PowerPoint could not follow the slide’s native animations."))
        }
    }

    func nativeSteps() -> NativeStepStatus? {
        guard let data = try? readUTF8(folder.appendingPathComponent("live-steps.tsv")) else { return nil }
        return NativeStepStatus.parse(data)
    }

    func checkNativeText() throws {
        _ = try invoke("TLCheckNativeText",timeout:2)
    }

    func hasMarker(_ name: String) -> Bool {
        FileManager.default.fileExists(atPath:folder.appendingPathComponent(name).path)
    }
    var nativeEdit: PreviewUpdate.NativeEdit? {
        switch try? readUTF8(folder.appendingPathComponent("insert-native-edit")) {
        case "shape": return .placedShapes
        case "text", "1": return .text
        default: return nil
        }
    }

    func takeAnimationNotice() -> String? {
        let file = folder.appendingPathComponent("animation-notice.txt")
        guard let message = try? readUTF8(file), !message.isEmpty else { return nil }
        try? FileManager.default.removeItem(at:file)
        return message
    }

    fileprivate func restorePreview(expectedKey: String) throws -> ReadyFrame? {
        guard watching else { return nil }
        switch try invoke("TLRestorePreview",timeout:80) {
        case 0: return nil  // PowerPoint became busy or changed slide.
        case 1:
            let geometry = try HostGeometry.read(at:folder)
            let scene = try SceneFormat.read(at:folder)
            guard geometry.key == expectedKey, case .editing(let steps) = nativeSteps(),
                  steps.key == expectedKey, scene.states.indices.contains(steps.watchedClick),
                  steps.lastClick == scene.states.count-1 else { return nil }
            return ReadyFrame(scene:scene,geometry:geometry,state:steps.watchedClick,steps:steps)
        default:
            throw HostError(failureText("PowerPoint could not refresh the selected click."))
        }
    }

    private func requestState(scene:TimelineScene,state:Int,entrance:Int) throws {
        try "\(scene.token)\t\(state)\t\(entrance)".write(to:folder.appendingPathComponent("request.tsv"),atomically:true,encoding:.utf8)
    }

    func selectCached(scene:TimelineScene,state:Int,entrance:Int,prior:NativeSteps) throws -> ReadyFrame? {
        guard watching, scene.states.indices.contains(state) else { return nil }
        try requestState(scene:scene,state:state,entrance:entrance)
        let result = try invoke("TLSelectCached",timeout:15)
        guard result >= 0 else { throw HostError(failureText("PowerPoint could not switch timeline states.")) }
        guard result == 1 else { return nil }
        let geometry = try HostGeometry.read(at:folder)
        guard case .editing(let steps) = nativeSteps(), steps.key == geometry.key,
              steps.matches(prior), steps.watchedClick == state else { return nil }
        return ReadyFrame(scene:scene,geometry:geometry,state:state,steps:steps)
    }

    func beginInsertion(scene: TimelineScene, state: Int, entrance:Int = 1) throws {
        try requestState(scene:scene,state:state,entrance:entrance)
        do {
            guard try invoke("TLBeginInsert",timeout:12) == 1 else {
                throw HostError(failureText("PowerPoint could not activate this timeline state."))
            }
            watching = true
        } catch {
            // A timed-out macro might still complete in PowerPoint. Finish is idempotent.
            if (error as NSError).code == -1712 { watching = true }
            throw error
        }
    }

    func finishInsertion() throws -> EditResult {
        guard watching else { return .clean }
        // Navigation events in PowerPoint settle and release the original slide
        // before posting this marker. Never interrupt the newly selected slide.
        if !hasMarker("insert-navigated"), try invoke("TLFinishInsert",timeout:15) != 1 {
            throw HostError(failureText("PowerPoint could not set the appearance of the new objects."))
        }
        watching = false
        let status = try? readUTF8(folder.appendingPathComponent("status.txt"))
        let notice = status.flatMap { $0.hasPrefix("WARN\t") ? String($0.dropFirst(5)) : nil }
        return EditResult(changed:status != "NOCHANGE",notice:notice)
    }

    private func failureText(_ fallback: String) -> String {
        for file in ["status.txt","error.txt"] {
            if let text = try? readUTF8(folder.appendingPathComponent(file)), !text.isEmpty, text != "OK" {
                return text.replacingOccurrences(of:"ERROR\t",with:"")
            }
        }
        return fallback
    }
}

final class TimelineController: NSObject, NSApplicationDelegate {
    private enum FrameAction {
        case select(Int)
        case append
        case move(Int, TimelineItem, CGPoint)
        case author(Int, TimelineItem, String, Int)
    }

    private let ui = TimelineUI()
    private let operations = DispatchQueue(label:"local.slideflow.powerpoint", qos:.userInitiated)
    private var bridge: PowerPointBridge?
    private var geometry: HostGeometry?
    private var scene: TimelineScene?
    private var liveStatus: NativeStepStatus?
    private var renderedSteps: NativeSteps?
    private var outline: TimelineScene?
    private var current = -1
    private var nativeEditing = false
    private var previewUpdate = PreviewUpdate()
    private var renderedState = 0
    private var nativeWindow: PowerPointWindow?
    private var previewWindow: PowerPointWindow?
    private var attachedWindowID: Int?
    private var hostProcess: NSRunningApplication?
    private var request = UUID()
    private var queuedState: Int?
    private var pendingNotice: String?
    private let initialMaster = TimelineScene(token:"",size:CGSize(width:16,height:9),master:nil,
        states:[TimelineState(index:0,title:"View states",image:nil,items:[])],background:.white,backgroundImage:nil)
    private var timer: Timer?
    private var ribbonMonitor: Any?
    private var markerObserver: DispatchSourceFileSystemObject?
    private var working = false
    private var inspecting = false
    private var checkingText = false
    private var caretActivity = NativeCaretActivity()
    private var effectHint = EffectCountHint()
    private var nextCount = Date.distantPast
    private var countFailures = 0
    private var started = false
    private var prepared = false
    private var closing = false
    private var systemQuitRequested = false
    private var wasForeground = false
    private var lastDisplayedFrame: CGRect {
        nativeWindow?.frame ?? geometry.map { $0.frames(slideSize:scene?.size ?? CGSize(width:16,height:9)).window }
            ?? (NSScreen.main?.visibleFrame ?? .zero)
    }

    func applicationDidFinishLaunching(_ notification: Notification) {
        ui.onState = { [weak self] in self?.changeState($0) }
        ui.onClose = { [weak self] in self?.close() }
        ui.onMove = { [weak self] state, item, point in self?.move(state:state,item:item,target:point) }
        ui.onObjectClick = { [weak self] state, item in self?.selectObject(state:state,item:item) }
        ui.onClearSelection = { [weak self] state in self?.selectObject(state:state,item:nil) }
        ui.onAppend = { [weak self] in self?.append() }
        ui.onHide = { [weak self] state, item in
            self?.author(state:state,item:item,kind:"hide",preset:AnimationDefaults.current.exit)
        }
        ui.onAddAnimation = { [weak self] state, item, kind, preset in
            self?.author(state:state,item:item,kind:kind,preset:preset)
        }
        ui.onDefaultsChanged = { [weak self] defaults in
            guard let self, let bridge = self.bridge else { return }
            self.operations.async {
                do { try bridge.updateEntrance(defaults.entrance) }
                catch {
                    DispatchQueue.main.async {
                        guard !self.closing else { return }
                        self.ui.showNotice("Defaults saved. Select this state again to apply the new entrance here.")
                    }
                }
            }
        }
        NSWorkspace.shared.notificationCenter.addObserver(self, selector:#selector(applicationChanged),
                                                         name:NSWorkspace.didActivateApplicationNotification, object:nil)
        observeNativeDrawingTool()
        start()
    }

    private func observeNativeDrawingTool() {
        // If Accessibility is unavailable, the explicit Place control still works.
        guard AXIsProcessTrusted() else { return }
        ribbonMonitor = NSEvent.addGlobalMonitorForEvents(matching:.leftMouseUp) { [weak self] event in
            guard let self, self.current >= 0, !self.nativeEditing, !self.working, !self.closing,
                  let pid = self.ppt?.processIdentifier, NSWorkspace.shared.frontmostApplication?.processIdentifier == pid,
                  let window = self.nativeWindow, let point = event.cgEvent?.location else { return }
            let location = CGPoint(x:point.x,y:(NSScreen.screens.first?.frame.maxY ?? 0) - point.y)
            guard window.frame.contains(location), location.y >= window.frame.maxY - 190 else { return }
            let ticket = self.request
            let source = CGEventSourceStateID.combinedSessionState
            let clicks = CGEventSource.counterForEventType(source,eventType:.leftMouseDown)
            let keys = CGEventSource.counterForEventType(source,eventType:.keyDown)
            DispatchQueue.global(qos:.userInitiated).async {
                guard ribbonTextBoxIsArmed(at:point,pid:pid) else { return }
                DispatchQueue.main.async {
                    guard self.request == ticket, !self.closing, !self.nativeEditing, !self.working,
                          self.nativeWindow?.id == window.id, NSWorkspace.shared.frontmostApplication?.processIdentifier == pid,
                          NSEvent.pressedMouseButtons == 0,
                          CGEventSource.counterForEventType(source,eventType:.leftMouseDown) == clicks,
                          CGEventSource.counterForEventType(source,eventType:.keyDown) == keys else { return }
                    self.ui.setNativeDrawingToolActive(true,confirmed:true)
                }
            }
        }
    }
    func application(_ application: NSApplication, open urls: [URL]) {
        if urls.contains(where: {
            let scheme = $0.scheme?.lowercased()
            return (scheme == "pptimeline" || scheme == "slideflow-timeline") && $0.host?.lowercased() == "open"
        }) {
            DispatchQueue.main.async { self.reopen() }
        }
    }
    func applicationShouldHandleReopen(_ sender:NSApplication, hasVisibleWindows flag:Bool) -> Bool {
        reopen()
        return true
    }
    private func reopen() {
        guard !closing else { return }
        if !started { start(); return }
        if !prepared { if !working { start() }; return }
        attachedWindowID = nil
        nativeWindow = nil
        enterMaster(clearScene:true)
    }
    private var ppt: NSRunningApplication? {
        guard let hostProcess, !hostProcess.isTerminated else { return nil }
        return hostProcess
    }
    private var foreground: Bool {
        guard let pid = NSWorkspace.shared.frontmostApplication?.processIdentifier else { return false }
        return pid == ppt?.processIdentifier || pid == ProcessInfo.processInfo.processIdentifier
    }
    private func start() {
        guard !working, !closing else { return }
        started = true
        working = true
        setMessage("Connecting to PowerPoint…")
        // PowerPoint's support installer addresses the primary application. Bind all
        // subsequent events and overlays to this same process for this session.
        if let app = NSRunningApplication.runningApplications(withBundleIdentifier:PowerPointCall.bundle)
            .filter({ !$0.isTerminated }).min(by:{ ($0.launchDate ?? .distantPast) < ($1.launchDate ?? .distantPast) }) {
            hostProcess = app
            // Opening the companion explicitly brings the current PowerPoint document forward.
            _ = app.activate(options:[])
            prepare()
        } else if let url = NSWorkspace.shared.urlForApplication(withBundleIdentifier:PowerPointCall.bundle) {
            let config = NSWorkspace.OpenConfiguration()
            config.activates = true
            NSWorkspace.shared.openApplication(at:url,configuration:config) { [weak self] opened, err in
                DispatchQueue.main.async {
                    if let err { self?.working = false; self?.setMessage(err.localizedDescription) }
                    else { self?.hostProcess = opened; self?.prepare() }
                }
            }
        } else {
            working = false
            setMessage("Install Microsoft PowerPoint for Mac, then open PPTimeline.")
        }
    }
    private func prepare() {
        guard !closing else { return }
        let pid = ppt?.processIdentifier
        operations.async {
            do {
                let bridge = try PowerPointBridge(processIdentifier:pid)
                do {
                    try bridge.enableSupport()
                    try bridge.startNativeSteps()
                } catch { bridge.cleanup(); throw error }
                DispatchQueue.main.async {
                    if self.closing { bridge.cleanup(); return }
                    self.bridge = bridge
                    self.prepared = true
                    self.working = false
                    self.ui.hide()
                    self.observeMarkers(in:bridge.folder)
                    self.startTimer()
                    self.tick()
                }
            } catch {
                DispatchQueue.main.async {
                    guard !self.closing else { return }
                    self.working = false
                    self.setMessage(self.readable(error))
                }
            }
        }
    }
    private func startTimer() {
        timer?.invalidate()
        let timer = Timer(timeInterval:0.85,repeats:true) { [weak self] _ in self?.tick() }
        timer.tolerance = 0.16
        RunLoop.main.add(timer,forMode:.common)
        self.timer = timer
    }
    @objc private func applicationChanged() {
        guard prepared, !closing else { return }
        if !foreground {
            wasForeground = false
            ui.hide()
        } else {
            tick()
        }
    }
    // File notifications let a paste reveal its object even when there was no mouse click.
    // Reading the directory and WindowServer never dispatches a macro to the native editor.
    private func observeMarkers(in folder: URL) {
        let descriptor = open(folder.path, O_EVTONLY)
        guard descriptor >= 0 else { return }
        let observer = DispatchSource.makeFileSystemObjectSource(fileDescriptor:descriptor,eventMask:.write,queue:.main)
        observer.setEventHandler { [weak self] in self?.checkMarkers() }
        observer.setCancelHandler { Darwin.close(descriptor) }
        markerObserver = observer
        observer.resume()
    }

    private func checkMarkers() {
        guard prepared, !closing, !working, let bridge else { return }
        if let notice = bridge.takeAnimationNotice() { ui.showNotice(notice) }
        if current >= 0, bridge.hasMarker("insert-navigated") {
            enterMaster(clearScene:true,focus:false)
            return
        }
        if current >= 0, bridge.hasMarker("insert-show") {
            wasForeground = false
            ui.hide()
            return
        }
        // Defer ordinary redraw/selection notifications until the button is up.
        // A document switch or slide show above can still cancel the gesture.
        guard !ui.hasStateDrag else { return }
        if current >= 0 {
            let edit = bridge.nativeEdit, settled = bridge.hasMarker("insert-native-settled")
            previewUpdate.observe(edit:edit,settled:settled)
            if previewUpdate.editing && !nativeEditing {
                nativeEditing = true
                ui.showNativeEditing()
            } else if nativeEditing && (edit == .placedShapes || settled) {
                nativeEditing = false
                display()
            }
        }
        guard let status = bridge.nativeSteps(), liveStatus != status else { return }
        updateNativeSteps(status)
    }

    private func updateNativeSteps(_ status: NativeStepStatus) {
        liveStatus = status
        switch status {
        case .showing:
            wasForeground = false
            ui.hide()
        case .idle:
            outline = nil
            scene = nil
            renderedSteps = nil
            if current >= 0 { enterMaster(clearScene:true,focus:false) }
            else { display() }
        case .editing(let steps):
            if steps.matches(renderedSteps), scene != nil { outline = nil }
            else {
                outline = (scene ?? initialMaster).nativeOutline(lastClick:steps.lastClick)
                if current >= 0 { previewUpdate.invalidate() }
            }
            if current >= 0 {
                // If the original click moved, VBA follows the same native anchor.
                // If it vanished, settle against the old anchor before exposing Master.
                guard geometry?.key == steps.key, steps.watchedClick >= 0 else {
                    if steps.watchedClick == -2 {
                        pendingNotice = "The selected click was removed or its order became ambiguous. Timeline returned to Master."
                    }
                    enterMaster(clearScene:geometry?.key != steps.key,focus:false)
                    return
                }
                current = steps.watchedClick
            }
            display()
        }
    }

    private func tick() {
        guard prepared, !closing, let bridge else { return }
        guard let app = ppt else { terminate(); return }
        guard foreground else {
            if wasForeground { ui.hide() }
            wasForeground = false
            return
        }
        guard !working else { return }
        checkMarkers()
        if working || liveStatus == .showing || (current >= 0 && bridge.hasMarker("insert-show")) { return }
        let previous = nativeWindow
        nativeWindow = PowerPointWindow.visible(for:app,attachedTo:attachedWindowID)
        guard let window = nativeWindow else {
            if wasForeground { ui.hide() }
            wasForeground = false
            return
        }
        if let oldID = attachedWindowID, oldID != window.id {
            attachedWindowID = window.id
            enterMaster(clearScene:true,focus:false)
            return
        }
        attachedWindowID = window.id
        guard !ui.hasStateDrag else { return }
        inspectNativeCaret(bridge:bridge,app:app,window:window)
        if current >= 0, let baseline = previewWindow, baseline.frame.size != window.frame.size,
           previous?.frame.size != window.frame.size {
            previewUpdate.windowResized()
        }
        if !checkingText, current >= 0, previewUpdate.canRestore, let key = geometry?.key,
           mayRestore(in:window,app:app) {
            restorePreview(bridge:bridge,app:app,window:window,key:key)
            return
        }
        inspectNativeCounts(bridge:bridge,pid:app.processIdentifier,windowID:window.id)
        guard !wasForeground || previous != window else { return }
        wasForeground = true
        display()
    }

    // Some PowerPoint builds report caret entry and exit but no selection
    // event when the text first changes. Probe the armed text range once per
    // burst, using only system-wide event age/count, never key codes or text.
    private func inspectNativeCaret(bridge:PowerPointBridge,app:NSRunningApplication,window:PowerPointWindow) {
        guard !checkingText, current >= 0, !nativeEditing, let key = geometry?.key,
              NSEvent.pressedMouseButtons == 0, NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier,
              bridge.hasMarker("insert-native-caret") else { return }
        let source = CGEventSourceStateID.combinedSessionState
        let age = CGEventSource.secondsSinceLastEventType(source,eventType:.keyDown)
        let count = CGEventSource.counterForEventType(source,eventType:.keyDown)
        guard caretActivity.claim(armed:!bridge.hasMarker("insert-native-edit"),keyAge:age,eventCount:count) else { return }
        let ticket = request
        checkingText = true
        operations.async {
            let stillCurrent = DispatchQueue.main.sync {
                self.request == ticket && !self.closing && !self.working && !self.nativeEditing &&
                self.current >= 0 && self.geometry?.key == key && NSEvent.pressedMouseButtons == 0 &&
                NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier &&
                PowerPointWindow.visible(for:app,attachedTo:window.id)?.id == window.id
            }
            if stillCurrent, bridge.hasMarker("insert-native-caret"), !bridge.hasMarker("insert-native-edit"),
               !bridge.hasMarker("insert-navigated"), !bridge.hasMarker("insert-show") {
                // Deselecting the range also compares the final text if PowerPoint
                // was busy and could not service the optional first-change probe.
                try? bridge.checkNativeText()
            }
            DispatchQueue.main.async {
                self.checkingText = false
                self.checkMarkers()
            }
        }
    }

    // A render exports images and briefly uses PowerPoint's scratch presentation.
    // Wait for a quiet foreground editor, even if a native edit already settled.
    private func mayRestore(in window:PowerPointWindow,app:NSRunningApplication) -> Bool {
        let source = CGEventSourceStateID.combinedSessionState
        return foreground && !ui.hasStateDrag && !app.isTerminated && NSEvent.pressedMouseButtons == 0 &&
            CGEventSource.secondsSinceLastEventType(source,eventType:.keyDown) > 0.6 &&
            CGEventSource.secondsSinceLastEventType(source,eventType:.leftMouseUp) > 0.4 &&
            PowerPointWindow.visible(for:app,attachedTo:window.id) == window
    }

    private func restorePreview(bridge:PowerPointBridge,app:NSRunningApplication,window:PowerPointWindow,key:String) {
        let ticket = request
        let layoutOnly = !previewUpdate.needsArtwork
        let previousScene = scene, previousSteps = renderedSteps, previousIndex = renderedState
        working = true
        ui.setBusy(true)
        operations.async {
            let result = Result { () throws -> ReadyFrame? in
                guard DispatchQueue.main.sync(execute:{
                    self.request == ticket && !self.closing && self.current >= 0 &&
                    self.geometry?.key == key && self.mayRestore(in:window,app:app)
                }), bridge.nativeEdit != .text, !bridge.hasMarker("insert-navigated"),
                    !bridge.hasMarker("insert-show") else { return nil }
                if layoutOnly, let previousScene, let previousSteps {
                    guard let geometry = try bridge.geometry(), geometry.key == key,
                          case .editing(let latest) = bridge.nativeSteps(), latest.matches(previousSteps),
                          latest.watchedClick == previousIndex else { return nil }
                    return ReadyFrame(scene:previousScene,geometry:geometry,state:previousIndex,steps:latest)
                }
                return try bridge.restorePreview(expectedKey:key)
            }
            DispatchQueue.main.async {
                guard self.request == ticket, !self.closing else { return }
                self.working = false
                self.ui.setBusy(false)
                switch result {
                case .success(.some(let frame)): self.accept(frame,bridge:bridge)
                case .success(.none):
                    self.checkMarkers()
                    if !self.working { self.selectQueuedState() }
                case .failure(let error):
                    self.previewUpdate.markFailed()
                    self.pendingNotice = "Couldn’t refresh this state. \(self.readable(error)) Select the state again to retry."
                    self.checkMarkers()
                    if !self.working { self.display(); self.selectQueuedState() }
                }
            }
        }
    }

    // PowerPoint can omit a selection event after a native paste or shape insertion.
    // Compare its raw slide.Shapes.Count with TLStatus from the displayed slide,
    // including invisible shapes and click markers. TLRestorePreview rechecks the
    // watched slide and reconciles insertion before exporting a frame.
    private func inspectNativeCounts(bridge:PowerPointBridge,pid:pid_t,windowID:Int) {
        guard !inspecting, Date() >= nextCount, case .editing(let steps) = liveStatus,
              NSEvent.pressedMouseButtons == 0 else { return }
        let ticket = request
        let expectedShapes = current >= 0 && !nativeEditing && !previewUpdate.needsArtwork &&
            geometry?.key == steps.key ? geometry?.shapeCount : nil
        inspecting = true
        nextCount = Date().addingTimeInterval(0.75)
        operations.async {
            func sameEditor() -> Bool {
                self.request == ticket && !self.working && !self.closing &&
                    !self.ui.hasStateDrag &&
                    self.liveStatus == .editing(steps) && self.nativeWindow?.id == windowID &&
                    NSWorkspace.shared.frontmostApplication?.processIdentifier == pid
            }
            let result = Result { () throws -> Void in
                guard DispatchQueue.main.sync(execute:sameEditor) else { return }
                let pending = bridge.hasMarker("metadata-pending")
                let observed = pending ? steps.effects : try PowerPointCall.count(.effects,processIdentifier:pid)
                let shapes = expectedShapes.flatMap { _ in try? PowerPointCall.count(.shapes,processIdentifier:pid) }
                // A native event may already have written the new count, or the user
                // may have navigated away before the Apple event returned.
                guard bridge.nativeSteps() == .editing(steps) else { return }
                let refresh = DispatchQueue.main.sync { () -> Bool in
                    guard sameEditor(), NSEvent.pressedMouseButtons == 0 else { return false }
                    if let shapes, let expectedShapes, shapes != expectedShapes, self.current >= 0,
                       self.geometry?.key == steps.key, self.geometry?.shapeCount == expectedShapes {
                        self.previewUpdate.invalidate()
                    }
                    if pending || observed != steps.effects {
                        // Avoid a metadata scan in the middle of a new click, text edit
                        // or drag. No keyboard event stream or keystrokes are read.
                        let source = CGEventSourceStateID.combinedSessionState
                        guard CGEventSource.secondsSinceLastEventType(source,eventType:.keyDown) > 0.6,
                              CGEventSource.secondsSinceLastEventType(source,eventType:.leftMouseUp) > 0.4,
                              let app = self.ppt,
                              PowerPointWindow.visible(for:app,attachedTo:windowID)?.id == windowID else { return false }
                    }
                    return pending || self.effectHint.needsRefresh(observed:observed,steps:steps)
                }
                // Fetch a fresh native outline for the *currently active* slide.
                // No cached count or document key is written back to PowerPoint.
                if refresh { try bridge.startNativeSteps() }
            }
            DispatchQueue.main.async {
                self.inspecting = false
                guard !self.closing else { return }
                switch result {
                case .success: self.countFailures = 0
                case .failure:
                    self.effectHint.retry()
                    self.countFailures = min(self.countFailures+1,5)
                    self.nextCount = Date().addingTimeInterval(Double(self.countFailures * 3))
                }
                self.checkMarkers()
                if self.previewUpdate.canRestore && !self.working { self.tick() }
            }
        }
    }

    private func display() {
        guard foreground, liveStatus != .showing, let window = nativeWindow else { ui.hide(); return }
        if current < 0 {
            ui.present(scene:outline ?? scene ?? initialMaster,state:-1,slideFrame:.zero,windowFrame:window.frame)
        } else if let scene, let geometry {
            if nativeEditing {
                ui.presentNative(scene:outline ?? scene,state:current,windowFrame:window.frame)
            } else {
                let rects = geometry.frames(slideSize:scene.size)
                let base = previewWindow?.frame ?? window.frame
                let dx = window.frame.minX - base.minX, dy = window.frame.minY - base.minY
                ui.setBackdropFrame(rects.backdrop?.offsetBy(dx:dx,dy:dy))
                ui.present(scene:scene,state:renderedState,slideFrame:rects.paper.offsetBy(dx:dx,dy:dy),windowFrame:window.frame)
            }
        }
        if let text = pendingNotice {
            pendingNotice = nil
            ui.showNotice(text)
        }
    }

    private func changeState(_ target:Int) {
        guard !closing else { return }
        if target < 0 { enterMaster(); return }
        if working { queuedState = target; return }
        if current != target || nativeEditing || previewUpdate.needed { frameAction(.select(target)) }
    }

    private func selectQueuedState() {
        guard let target = queuedState else { return }
        queuedState = nil
        changeState(target)
    }

    private func move(state:Int,item:TimelineItem,target:CGPoint) {
        guard !closing, !working, bridge != nil, current == state, renderedState == state, !nativeEditing,
              state >= 0, target.x.isFinite, target.y.isFinite, item.movable else {
            ui.resolveStateDrag()
            ui.showNotice("The state changed before you released the object. Drag it again on the current frame.")
            return
        }
        // A pending window resize or metadata check does not invalidate a drag.
        // The native move verifies the scene token and the displayed source pose.
        frameAction(.move(state,item,target))
    }

    private func selectObject(state:Int,item:TimelineItem?) {
        guard !working, !closing, !nativeEditing, current == state, renderedState == state,
              let scene, let bridge else { return }
        let ticket = request
        operations.async {
            guard DispatchQueue.main.sync(execute:{
                self.request == ticket && !self.working && !self.closing && !self.nativeEditing &&
                self.current == state && self.scene?.token == scene.token && self.foreground
            }) else { return }
            do { try bridge.selectObject(scene:scene,state:state,item:item) }
            catch {
                DispatchQueue.main.async {
                    guard self.request == ticket, !self.closing else { return }
                    self.ui.showNotice(self.readable(error))
                }
            }
        }
    }

    private func author(state:Int,item:TimelineItem,kind:String,preset:Int) {
        guard current == state, renderedState == state, state >= 0, !nativeEditing,
              kind != "hide" || state > 0 else { return }
        frameAction(.author(state,item,kind,preset))
    }

    private func append() { frameAction(.append) }

    // Finish the old click before capturing the next one's baseline. While a frame is
    // visible all insertion, editing, save and slideshow events originate in PowerPoint.
    private func frameAction(_ action:FrameAction) {
        guard !closing, !working, let bridge else { return }
        let ticket = UUID()
        request = ticket
        working = true
        ui.setBusy(true)
        let oldScene = scene, oldGeometry = geometry, oldRevision = renderedSteps
        let expectedKey: String?
        if case .editing(let steps) = liveStatus { expectedKey = steps.key }
        else { expectedKey = current >= 0 ? geometry?.key : nil }
        let wasNumbered = current >= 0, stalePreview = nativeEditing || outline != nil || previewUpdate.needed
        let originalState = current
        let defaults = AnimationDefaults.current
        operations.async {
            func requested() -> Bool {
                DispatchQueue.main.sync { self.request == ticket && !self.closing }
            }
            var notice: String?
            let result = Result { () throws -> ReadyFrame? in
                let editedNatively = bridge.hasMarker("insert-native-edit") || bridge.hasMarker("insert-native-settled")
                var discardedCache = false
                if case .select(let target) = action, wasNumbered, !stalePreview, !editedNatively,
                   let oldScene, let oldRevision, requested() {
                    if let frame = try bridge.selectCached(scene:oldScene,state:target,entrance:defaults.entrance,prior:oldRevision) {
                        return frame
                    }
                    discardedCache = true
                }
                let edits = try bridge.finishInsertion()
                notice = edits.notice
                // A submitted move or append should complete even if Master was immediately selected.
                if case .select = action, !requested() { return nil }
                guard let whereNow = try bridge.geometry() else {
                    throw HostError("Open a slide in PowerPoint’s Normal view to choose a timeline state.")
                }
                if let expectedKey, expectedKey != whereNow.key {
                    // A document switch or Save As can precede its native selection event.
                    // Publish the active slide's outline before accepting the next choice.
                    try bridge.startNativeSteps()
                    return nil
                }
                let latestRevision: NativeSteps?
                if case .editing(let steps) = bridge.nativeSteps() { latestRevision = steps }
                else { latestRevision = nil }
                var cached = !discardedCache && wasNumbered && !stalePreview && !editedNatively && !edits.changed && oldScene != nil
                    && oldRevision?.matches(latestRevision) == true && whereNow.shapeCount == oldGeometry?.shapeCount
                var resultScene: TimelineScene
                var target: Int
                switch action {
                case .select(let value):
                    target = value
                    if cached, let oldScene { resultScene = oldScene }
                    else { resultScene = try bridge.scene() }
                case .append:
                    let source: TimelineScene
                    if cached, let oldScene { source = oldScene }
                    else { source = try bridge.scene() }
                    try bridge.append(scene:source)
                    guard requested() else { return nil }
                    resultScene = try bridge.scene()
                    target = resultScene.states.count - 1
                    cached = false
                case .move(let state,let item,let point):
                    guard let oldScene else { return nil }
                    // TLCommit checks both the original slide token and displayed pose.
                    try bridge.move(scene:oldScene,state:state,item:item,target:point,style:defaults.move)
                    guard requested() else { return nil }
                    resultScene = try bridge.sceneAfterMove(state:state,item:item,target:point)
                    target = state
                    cached = false
                case .author(let state,let item,let kind,let preset):
                    guard let oldScene else { return nil }
                    try bridge.author(scene:oldScene,state:state,item:item,kind:kind,preset:preset)
                    guard requested() else { return nil }
                    resultScene = try bridge.scene()
                    target = kind == "hide" ? state : state + 1
                    cached = false
                }
                guard requested() else { return nil }
                target = min(target,resultScene.states.count - 1)
                // Validate the active native slide immediately before arming it. A change
                // to an earlier shape or click can reject the cached token during a scrub.
                var geo = whereNow
                if !cached {
                    guard let latest = try bridge.geometry(), latest.key == whereNow.key else { return nil }
                    geo = latest
                }
                guard requested() else { return nil }
                do {
                    try bridge.beginInsertion(scene:resultScene,state:target,entrance:defaults.entrance)
                } catch {
                    guard cached, !bridge.watching, requested(),
                          let latest = try bridge.geometry(), latest.key == whereNow.key else { throw error }
                    resultScene = try bridge.scene()
                    guard requested(), let fresh = try bridge.geometry(), fresh.key == whereNow.key else { return nil }
                    target = min(target,resultScene.states.count - 1)
                    try bridge.beginInsertion(scene:resultScene,state:target,entrance:defaults.entrance)
                    geo = fresh
                }
                let metadata: NativeSteps?
                if case .editing(let steps) = bridge.nativeSteps(), steps.key == geo.key,
                   steps.lastClick == resultScene.states.count-1, steps.watchedClick == target { metadata = steps }
                else { metadata = nil }
                return ReadyFrame(scene:resultScene,geometry:geo,state:target,steps:metadata)
            }
            var recovered:ReadyFrame?
            if case .failure(let error) = result, wasNumbered, requested(),
               let expectedKey, let location = try? bridge.geometry(), location.key == expectedKey {
                // An unsupported effect or an obsolete drag must leave the author
                // on the same slide and click. Re-read the native result: a write can
                // have succeeded even if the first render or the re-arm failed.
                do {
                    _ = try bridge.finishInsertion()
                    let restored = try bridge.scene()
                    guard let fresh = try bridge.geometry(), fresh.key == expectedKey, requested() else {
                        throw HostError("The active slide changed.")
                    }
                    let target = min(originalState, restored.states.count - 1)
                    try bridge.beginInsertion(scene:restored,state:target,entrance:defaults.entrance)
                    if case .editing(let steps) = bridge.nativeSteps(), steps.key == fresh.key,
                       steps.watchedClick == target, steps.lastClick == restored.states.count-1 {
                        recovered = ReadyFrame(scene:restored,geometry:fresh,state:target,steps:steps)
                        notice = self.readable(error)
                    }
                } catch { /* The normal failure path can fall back to the active Master. */ }
            }
            let recoveredFrame = recovered
            let needsSettle = bridge.watching
            DispatchQueue.main.async {
                guard self.request == ticket, !self.closing else { return }
                self.working = false
                self.ui.setBusy(false)
                if let notice { self.pendingNotice = notice }
                if let recoveredFrame {
                    self.accept(recoveredFrame,bridge:bridge)
                    if case .move = action { self.ui.resolveStateDrag() }
                    return
                }
                switch result {
                case .success(.some(let frame)):
                    self.accept(frame,bridge:bridge)
                    if case .move = action { self.ui.resolveStateDrag() }
                case .success(.none):
                    if case .move = action {
                        self.ui.resolveStateDrag()
                        self.pendingNotice = "The active slide changed while the move was being checked."
                    }
                    self.enterMaster(clearScene:true,focus:false)
                case .failure(let error):
                    if case .move = action { self.ui.resolveStateDrag() }
                    let detail = self.readable(error)
                    if case .select(let index) = action {
                        let title = index == 0 ? "Start" : "After click \(index)"
                        self.pendingNotice = "Couldn’t open \(title). \(detail)"
                    } else {
                        self.pendingNotice = detail
                    }
                    if case .editing(let steps) = bridge.nativeSteps() {
                        self.liveStatus = .editing(steps)
                        self.renderedSteps = nil
                        self.outline = self.initialMaster.nativeOutline(lastClick:steps.lastClick)
                        self.enterMaster(focus:false,settleInsertion:needsSettle)
                    } else {
                        self.enterMaster(clearScene:true,focus:false,settleInsertion:needsSettle)
                    }
                }
            }
        }
    }

    private func accept(_ frame:ReadyFrame,bridge:PowerPointBridge) {
        scene = frame.scene
        geometry = frame.geometry
        renderedSteps = frame.steps
        liveStatus = frame.steps.map(NativeStepStatus.editing)
        outline = nil
        current = frame.state
        renderedState = frame.state
        previewUpdate = PreviewUpdate()
        nativeEditing = bridge.nativeEdit == .text
        nativeWindow = ppt.flatMap { PowerPointWindow.visible(for:$0,attachedTo:attachedWindowID) }
        previewWindow = nativeWindow
        attachedWindowID = nativeWindow?.id ?? attachedWindowID
        wasForeground = foreground && nativeWindow != nil
        checkMarkers()
        if !working, liveStatus != .showing, !bridge.hasMarker("insert-show") {
            display()
            selectQueuedState()
        }
    }

    private func enterMaster(clearScene:Bool = false, focus:Bool = true, settleInsertion:Bool = false) {
        guard !closing else { return }
        let settle = settleInsertion || current >= 0 || working
        let ticket = UUID()
        request = ticket
        let previousState = current, previousScene = scene, previousGeometry = geometry
        queuedState = nil
        current = -1
        nativeEditing = false
        previewUpdate = PreviewUpdate()
        previewWindow = nil
        if clearScene {
            scene = nil
            geometry = nil
            renderedSteps = nil
            outline = nil
            liveStatus = nil
        }
        if focus, NSApp.isActive, foreground {
            NSApp.deactivate()
            _ = ppt?.activate(options:[])
        }
        if let app = ppt { nativeWindow = PowerPointWindow.visible(for:app,attachedTo:attachedWindowID) }
        wasForeground = foreground && nativeWindow != nil
        display()
        guard settle, let bridge else { return }
        working = true
        ui.setBusy(true)
        operations.async {
            let result = Result { try bridge.finishInsertion() }
            DispatchQueue.main.async {
                guard !self.closing, self.request == ticket else { return }
                self.working = false
                self.ui.setBusy(false)
                switch result {
                case .success(let edits):
                    if let notice = edits.notice { self.pendingNotice = notice }
                case .failure(let error):
                    // Keep the old armed destination visible when PowerPoint is busy.
                    // The next transition or close retries finishing the same objects.
                    if previousState >= 0, let previousScene {
                        self.current = previousState
                        self.scene = previousScene
                        self.geometry = previousGeometry
                        self.nativeEditing = true
                    }
                    self.pendingNotice = self.readable(error)
                }
                self.display()
                self.selectQueuedState()
            }
        }
    }

    private func setMessage(_ text:String) {
        if prepared, !foreground { ui.hide(); return }
        ui.showMessage(text,windowFrame:lastDisplayedFrame)
    }

    private func readable(_ error:Error) -> String {
        switch (error as NSError).code {
        case -1743,-1744: return "Allow PPTimeline to control PowerPoint in System Settings → Privacy & Security → Automation, then reopen Timeline."
        case -1712: return "PowerPoint took too long to respond. Finish any open dialog and reopen Timeline to see the current slide."
        default: return error.localizedDescription
        }
    }
    private func close() {
        guard !closing else { return }
        let ticket = UUID()
        request = ticket
        working = true
        queuedState = nil
        ui.hide()
        guard let bridge else { terminate(); return }
        operations.async {
            let result = Result { try bridge.finishInsertion() }
            DispatchQueue.main.async {
                guard self.request == ticket, !self.closing else { return }
                switch result {
                case .success: self.terminate()
                case .failure(let error):
                    self.working = false
                    self.ui.setBusy(false)
                    self.nativeEditing = true
                    self.pendingNotice = self.readable(error)
                    self.display()
                    if self.systemQuitRequested {
                        self.systemQuitRequested = false
                        NSApp.reply(toApplicationShouldTerminate:false)
                    }
                }
            }
        }
    }
    private func terminate() {
        guard !closing else { return }
        closing = true
        markerObserver?.cancel()
        timer?.invalidate()
        ui.hide()
        let bridge = self.bridge
        // Finish a gesture already submitted before removing the session's files.
        operations.async {
            bridge?.cleanup()
            DispatchQueue.main.async {
                if self.systemQuitRequested { NSApp.reply(toApplicationShouldTerminate:true) }
                else { NSApp.terminate(nil) }
            }
        }
    }
    func applicationShouldTerminate(_ sender:NSApplication) -> NSApplication.TerminateReply {
        if closing { return .terminateNow }
        if !systemQuitRequested {
            systemQuitRequested = true
            DispatchQueue.main.async { self.close() }
        }
        return .terminateLater
    }
    func applicationWillTerminate(_ notification: Notification) {
        timer?.invalidate()
        if let ribbonMonitor { NSEvent.removeMonitor(ribbonMonitor) }
        NSWorkspace.shared.notificationCenter.removeObserver(self)
    }
}

#if !TIMELINE_TESTS
@main
struct TimelineApp {
    static func main() {
        let app = NSApplication.shared
        let controller = TimelineController()
        app.setActivationPolicy(.accessory)
        app.delegate = controller
        withExtendedLifetime(controller) { app.run() }
    }
}
#endif
