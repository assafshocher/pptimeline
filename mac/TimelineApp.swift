import AppKit
import Foundation
import CryptoKit
import UniformTypeIdentifiers

struct TimelineItem {
    let key: String
    let name: String
    let rect: CGRect
    let movable: Bool
    let image: NSImage?
    var logicalKey: String? = nil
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
    var hasCompletedNativeEdit: Bool { canRestore && (signal == .placedShapes || signal == .settled) }

    func remainingQuietTime(keyAge:TimeInterval, mouseUpAge:TimeInterval) -> TimeInterval {
        let keyDelay:TimeInterval = hasCompletedNativeEdit ? 0.18 : 0.6
        let mouseDelay:TimeInterval = hasCompletedNativeEdit ? 0.12 : 0.4
        return max(0, keyDelay - keyAge, mouseDelay - mouseUpAge)
    }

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

// A marker can remain on disk after an earlier insertion. Snapshot both files
// at Draw time and accept only a later write for the same watched slide/click.
struct PlacementMarkers: Equatable {
    struct Stamp: Equatable { let modified:Date; let inode:UInt64 }
    var shape:Stamp?
    var settled:Stamp?
    func finished(since initial:Self)->Bool {
        (shape != nil && shape != initial.shape) || (settled != nil && settled != initial.settled)
    }
}

struct PlacementWatch {
    let window:Int, click:Int, key:String, ticket:UUID, initial:PlacementMarkers
    func matches(window:Int?,key:String?,click:Int,ticket:UUID,status:NativeStepStatus?)->Bool {
        guard self.window==window,self.key==key,self.click==click,self.ticket==ticket,
              case .editing(let steps)=status else { return false }
        return steps.key==self.key && steps.watchedClick==self.click
    }
}

struct NativeCaretActivity {
    private enum Event:Equatable { case keyboard(UInt32), click(UInt32) }
    private var checkedEvent: Event?

    mutating func claim(armed:Bool,keyAge:TimeInterval,eventCount:UInt32,
                        clickAge:TimeInterval = .infinity,clickCount:UInt32 = 0,editingText:Bool = false) -> Bool {
        let newest: Event = clickAge < keyAge ? .click(clickCount) : .keyboard(eventCount)
        guard armed, editingText || (0...2).contains(min(keyAge,clickAge)), checkedEvent != newest else { return false }
        checkedEvent = newest
        return true
    }

    mutating func retry() { checkedEvent = nil }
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
            guard (10...11).contains(f.count), let state = Int(f[1]), (0...last).contains(state),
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
                                    movable: ["1", "true", "yes"].contains(f[9].lowercased()), image: spriteCache[id],
                                    logicalKey:f.count == 11 && !f[10].isEmpty ? String(f[10]) : nil)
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

    static func drawingPicker(for app:NSRunningApplication,attachedTo id:Int)->Bool {
        let rows=CGWindowListCopyWindowInfo([.optionOnScreenOnly,.excludeDesktopElements],kCGNullWindowID) as? [[String:Any]] ?? []
        let pid=app.processIdentifier
        if drawingPicker(in:rows,pid:pid,attachedTo:id) { return true }
        // Some macOS releases host application menus outside Office's window
        // list. Confirm the actual selected menu and the underlying normal window.
        guard drawingPicker(in:rows,pid:pid,attachedTo:id,insertMenuSelected:true), AXIsProcessTrusted() else {return false}
        let ax=AXUIElementCreateApplication(pid)
        AXUIElementSetMessagingTimeout(ax,0.10)
        func value(_ e:AXUIElement,_ key:String) -> CFTypeRef? {
            var v:CFTypeRef?
            return AXUIElementCopyAttributeValue(e,key as CFString,&v) == .success ? v : nil
        }
        guard let menu=value(ax,kAXMenuBarAttribute),CFGetTypeID(menu)==AXUIElementGetTypeID(),
              let items=value(menu as! AXUIElement,kAXChildrenAttribute) as? [AXUIElement] else { return false }
        return items.contains { item in
            value(item,kAXTitleAttribute) as? String == "Insert" && (value(item,kAXSelectedAttribute) as? NSNumber)?.boolValue == true
        }
    }

    static func drawingPicker(in list:[[String:Any]],pid:pid_t,attachedTo id:Int,insertMenuSelected:Bool=false)->Bool {
        var hasPicker = false
        for w in list where w[kCGWindowOwnerPID as String] as? Int == Int(pid) {
            guard let level=w[kCGWindowLayer as String] as? Int,let n=w[kCGWindowNumber as String] as? Int,
                  let b=w[kCGWindowBounds as String] as? [String:Any],let r=CGRect(dictionaryRepresentation:b as CFDictionary) else { continue }
            if level == NSWindow.Level.normal.rawValue && r.width >= 180 && r.height >= 100 { return n == id && (hasPicker || insertMenuSelected) }
            let name=(w[kCGWindowName as String] as? String ?? "").lowercased()
            if level == NSWindow.Level.popUpMenu.rawValue || level == NSWindow.Level.mainMenu.rawValue ||
                (level > NSWindow.Level.normal.rawValue && ["shapes","insert shape","insert shapes"].contains(name)) { hasPicker = true; continue }
            if level >= NSWindow.Level.modalPanel.rawValue && r.width >= 180 && r.height >= 100 { return false }
        }
        return false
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

// A menu action or a selected drawing control is positive evidence. Merely
// opening Insert, hovering a shape, or pressing a gallery heading is not.
struct DrawingControl {
    let role: String
    let title: String
    var identifier: String = ""
    var enabled = true
    var checked = false
    var submenu = false
}

enum DrawingCommand {
    static func checkedTextBox(_ control:DrawingControl) -> Bool {
        control.enabled && control.checked && control.role == kAXCheckBoxRole &&
            (control.title == "Text Box" || ["TextBoxInsert","TextBoxInsertHorizontal","TextBoxInsertVertical"].contains(control.identifier))
    }

    static func singlePlacement(_ control:DrawingControl, ancestors:[DrawingControl]) -> Bool {
        guard control.enabled, !control.submenu,
              [kAXMenuItemRole,kAXButtonRole,kAXRadioButtonRole,kAXCellRole,kAXCheckBoxRole].contains(control.role),
              !control.title.isEmpty else { return false }
        let titles = ancestors.map { $0.title.lowercased() }
        let name = control.title.lowercased()
        let inInsertMenu = ancestors.contains { $0.role == kAXMenuBarItemRole && $0.title == "Insert" }
        if name == "text box" && inInsertMenu && control.role == kAXMenuItemRole { return true }
        let shapeMenu = inInsertMenu && titles.contains(where:{ ["shape","shapes"].contains($0) })
        let galleryContainer = ancestors.contains { [kAXMenuRole,kAXGridRole,kAXListRole,kAXOutlineRole].contains($0.role) }
        let insertGallery = ancestors.contains { $0.identifier == "ShapesInsertGallery" } ||
            (titles.contains("insert shapes") && galleryContainer)
        guard shapeMenu || insertGallery,
              !([name]+titles).contains(where:{ $0.contains("change shape") || $0.contains("edit shape") }),
              !["shape","shapes","insert shapes","recently used shapes","more shapes","new drawing canvas",
                "lines","rectangles","basic shapes","block arrows","equation shapes","flowchart","stars and banners",
                "callouts","action buttons","lock drawing mode","curve","scribble"].contains(name),
              !name.hasPrefix("freeform"),
              !name.hasSuffix("…"), !name.hasSuffix("...") else { return false }
        return true
    }
}

struct DrawingPress {
    var point: CGPoint
    var click: UInt32
    var keys: UInt32
    var ticket: UUID

    func matches(_ release:DrawingPress) -> Bool {
        click == release.click && keys == release.keys && ticket == release.ticket &&
            hypot(point.x-release.point.x,point.y-release.point.y) <= 4
    }
}

struct DrawingInput: Equatable {
    let ticket: UUID
    let window: Int
    let state: Int
    let clicks: UInt32
    let keys: UInt32
}

// Keep the latest unfinished input if a cached preview is being refreshed.
// An idle host tick can only drain an existing request.
struct DrawingProbeQueue {
    var pending: DrawingInput?
    var checking = false

    mutating func take(current:DrawingInput?,ready:Bool) -> DrawingInput? {
        guard let pending else { return nil }
        guard current == pending else { self.pending = nil; return nil }
        guard ready, !checking else { return nil }
        self.pending = nil
        checking = true
        return pending
    }
}

private struct DrawingElement {
    let control: DrawingControl
    let parent: AXUIElement?

    init?(_ element:AXUIElement) {
        // Read a single ancestor at a time. Never walk PowerPoint's slide tree.
        let names = [kAXRoleAttribute,kAXTitleAttribute,kAXDescriptionAttribute,kAXIdentifierAttribute,
                     kAXEnabledAttribute,kAXValueAttribute,kAXParentAttribute]
        var result:CFArray?
        guard AXUIElementCopyMultipleAttributeValues(element,names as CFArray,[],&result) == .success,
              let values = result as? [AnyObject], values.count == names.count,
              let role = values[0] as? String else { return nil }
        let title = (values[1] as? String).flatMap { $0.isEmpty ? nil : $0 } ?? (values[2] as? String ?? "")
        var childCount = 0
        if role == kAXMenuItemRole { AXUIElementGetAttributeValueCount(element,kAXChildrenAttribute as CFString,&childCount) }
        control = DrawingControl(role:role,title:title,identifier:values[3] as? String ?? "",
                                 enabled:(values[4] as? NSNumber)?.boolValue ?? (role == kAXMenuItemRole),
                                 checked:(values[5] as? NSNumber)?.boolValue == true,submenu:childCount>0)
        parent = CFGetTypeID(values[6]) == AXUIElementGetTypeID() ? (values[6] as! AXUIElement) : nil
    }

    static func at(_ point:CGPoint,app:AXUIElement) -> DrawingElement? {
        var hit:AXUIElement?
        guard AXUIElementCopyElementAtPosition(app,Float(point.x),Float(point.y),&hit) == .success,
              let hit else { return nil }
        return DrawingElement(hit)
    }

    // A ribbon icon's leaf can be an AXImage or AXStaticText below its button.
    func actionable() -> DrawingElement? {
        var node = self
        for _ in 0..<3 {
            if ![kAXImageRole,kAXStaticTextRole].contains(node.control.role) { return node }
            guard let p = node.parent, let next = DrawingElement(p) else { return nil }
            node = next
        }
        return nil
    }

    func isPlacementCommand() -> Bool {
        guard let leaf = actionable(),
              [kAXMenuItemRole,kAXButtonRole,kAXRadioButtonRole,kAXCellRole,kAXCheckBoxRole].contains(leaf.control.role),
              leaf.control.enabled, !leaf.control.submenu else { return false }
        var ancestors:[DrawingControl] = [], parent = leaf.parent
        for _ in 0..<12 {
            guard let p = parent, let node = DrawingElement(p), node.control.role != kAXApplicationRole else { break }
            ancestors.append(node.control)
            if node.control.role == kAXWindowRole { break }
            parent = node.parent
        }
        return DrawingCommand.singlePlacement(leaf.control,ancestors:ancestors)
    }
}

private final class DrawingMenuObserver {
    let observer: AXObserver
    let selected: (AXUIElement) -> Void

    init?(pid:pid_t,app:AXUIElement,selected:@escaping (AXUIElement)->Void) {
        self.selected = selected
        var raw: AXObserver?
        guard AXObserverCreate(pid,{ _,element,_,ptr in
            guard let ptr else { return }
            Unmanaged<DrawingMenuObserver>.fromOpaque(ptr).takeUnretainedValue().selected(element)
        },&raw) == .success, let raw else { return nil }
        observer = raw
        guard AXObserverAddNotification(raw,app,kAXMenuItemSelectedNotification as CFString,
                                        Unmanaged.passUnretained(self).toOpaque()) == .success else { return nil }
        CFRunLoopAddSource(CFRunLoopGetMain(),AXObserverGetRunLoopSource(raw),.commonModes)
    }

    deinit {
        CFRunLoopRemoveSource(CFRunLoopGetMain(),AXObserverGetRunLoopSource(observer),.commonModes)
    }
}

private func fourCC(_ value: String) -> UInt32 {
    return value.utf8.reduce(0) { ($0 << 8) | UInt32($1) }
}

enum PowerPointCall {
    static let bundle = "com.microsoft.Powerpoint"
    enum Collection { case effects, shapes }
    private static func propertyPath(_ path:[String]) throws -> NSAppleEventDescriptor {
        var container = NSAppleEventDescriptor.null()
        for property in path {
            let record = NSAppleEventDescriptor.record()
            record.setDescriptor(NSAppleEventDescriptor(typeCode:fourCC("prop")),forKeyword:fourCC("want"))
            record.setDescriptor(NSAppleEventDescriptor(enumCode:fourCC("prop")),forKeyword:fourCC("form"))
            record.setDescriptor(NSAppleEventDescriptor(typeCode:fourCC(property)),forKeyword:fourCC("seld"))
            record.setDescriptor(container,forKeyword:fourCC("from"))
            guard let specifier = record.coerce(toDescriptorType:fourCC("obj ")) else {
                throw HostError("Could not address the active PowerPoint document.")
            }
            container = specifier
        }
        return container
    }
    static func activeDocument(processIdentifier:pid_t) throws -> String {
        let event = NSAppleEventDescriptor(eventClass:fourCC("core"),eventID:fourCC("getd"),
            targetDescriptor:NSAppleEventDescriptor(processIdentifier:processIdentifier),returnID:-1,transactionID:0)
        event.setParam(try propertyPath(["AAPr","fNam"]),forKeyword:fourCC("----"))
        let reply = try event.sendEvent(options:[.waitForReply,.neverInteract],timeout:5)
        guard (reply.paramDescriptor(forKeyword:fourCC("errn"))?.int32Value ?? 0) == 0,
              let name = reply.paramDescriptor(forKeyword:fourCC("----"))?.stringValue, !name.isEmpty else {
            throw HostError("Open a presentation in PowerPoint before exporting.")
        }
        return name
    }
    // Count native elements without invoking a macro on the editor's input stack.
    static func countEvent(_ collection:Collection,processIdentifier:pid_t) throws -> NSAppleEventDescriptor {
        let container = try propertyPath(collection == .shapes ? ["AAWn","pVEW","pSLD"] : ["AAWn","pVEW","pSLD","pSTL","tMSQ"])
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
    let steps: NativeSteps
}

struct StatePDF {
    let directory:URL
    let url:URL
    let pages:Int
    let warnings:String

    static func read(record:String,in folder:URL,status:Int) throws -> StatePDF {
        let parts = record.components(separatedBy:"\t")
        if parts.first == "ERROR" { throw HostError(parts.dropFirst().joined(separator:" ")) }
        guard status == 1, parts.count == 4, parts[0] == "OK", let pages = Int(parts[2]), pages > 0,
              parts[1].hasPrefix("PPTimeline-PDF-"), (15...100).contains(parts[1].count),
              parts[1].utf8.allSatisfy({ (65...90).contains($0) || (97...122).contains($0) || (48...57).contains($0) || $0 == 45 }) else {
            throw HostError("PowerPoint did not return a valid PDF export result.")
        }
        let directory = folder.appendingPathComponent(parts[1],isDirectory:true)
        let attributes = try directory.resourceValues(forKeys:[.isDirectoryKey,.isSymbolicLinkKey])
        guard attributes.isDirectory == true, attributes.isSymbolicLink != true else {
            throw HostError("PowerPoint returned an invalid export folder.")
        }
        let result = StatePDF(directory:directory,url:directory.appendingPathComponent("states.pdf"),pages:pages,warnings:parts[3])
        do {
            let pdf = try result.url.resourceValues(forKeys:[.isRegularFileKey,.isSymbolicLinkKey])
            guard pdf.isRegularFile == true, pdf.isSymbolicLink != true else { throw HostError("The exported PDF is missing.") }
            let handle = try FileHandle(forReadingFrom:result.url)
            defer { try? handle.close() }
            guard try handle.read(upToCount:5) == Data("%PDF-".utf8) else { throw HostError("PowerPoint returned an incomplete PDF.") }
            return result
        } catch { result.discard(); throw error }
    }
    func discard() { try? FileManager.default.removeItem(at:directory) }
}

struct PDFDestination {
    let url:URL
    private let original:Fingerprint?
    private struct Fingerprint:Equatable {
        let device:dev_t
        let inode:ino_t
        let size:off_t
        let seconds:Int
        let nanoseconds:Int
    }
    private static func fingerprint(_ url:URL) throws -> Fingerprint? {
        var entry = stat()
        guard lstat(url.path,&entry) == 0 else {
            if errno == ENOENT { return nil }
            throw NSError(domain:NSPOSIXErrorDomain,code:Int(errno))
        }
        guard entry.st_mode & S_IFMT == S_IFREG else { throw HostError("Choose a regular PDF file as the destination.") }
        return Fingerprint(device:entry.st_dev,inode:entry.st_ino,size:entry.st_size,
                           seconds:entry.st_mtimespec.tv_sec,nanoseconds:entry.st_mtimespec.tv_nsec)
    }
    init(_ url:URL) throws {
        self.url = url
        original = try Self.fingerprint(url)
    }
    func publish(_ pdf:StatePDF) throws {
        let fm = FileManager.default
        let staging = try fm.url(for:.itemReplacementDirectory,in:.userDomainMask,appropriateFor:url,create:true)
        defer { try? fm.removeItem(at:staging) }
        let copy = staging.appendingPathComponent("Timeline.pdf")
        try fm.copyItem(at:pdf.url,to:copy)
        guard try Self.fingerprint(url) == original else {
            throw HostError("The destination changed after it was chosen. Export again to choose the current file.")
        }
        if original == nil { try fm.moveItem(at:copy,to:url) }
        else { _ = try fm.replaceItemAt(url,withItemAt:copy) }
    }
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
    private var followingSteps = false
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
    func cleanup() {
        if followingSteps { _ = try? invoke("TLLiveStop",timeout:2); followingSteps = false }
        try? FileManager.default.removeItem(at:folder)
    }

    private func invoke(_ name:String,timeout:TimeInterval) throws -> Int {
        try runMacro(name,[folder.path],timeout)
    }

    func drawingToolIsPressed() -> Bool {
        watching && (try? invoke("TLNativeDrawingTool",timeout:0.8)) == 1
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

    func context(forStateSelection:Bool = false) throws -> HostContext {
        let status = try invoke(forStateSelection ? "TLStateStatus" : "TLStatus",timeout:1.7)
        if status == 1 { return .editing(try HostGeometry.read(at:folder)) }
        if status == -1 { throw HostError(failureText("PowerPoint could not locate the slide canvas.")) }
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
    func geometry(forStateSelection:Bool = false) throws -> HostGeometry? {
        if case .editing(let geometry) = try context(forStateSelection:forStateSelection) { return geometry }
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
    func selectObject(scene:TimelineScene,state:Int,item:TimelineItem?,forRibbon:Bool = false) throws {
        guard watching else { throw HostError("Choose a timeline state to select its object in PowerPoint.") }
        var args = [folder.path,scene.token,String(state),item?.key ?? "0"]
        if forRibbon { args.append("ribbon") }
        guard try runMacro("TLSelectObject",args,5) == 1 else {
            throw HostError(failureText("PowerPoint could not select this object."))
        }
    }
    func releaseRibbonSelection(token:String,state:Int,id:String) {
        guard watching else { return }
        _ = try? runMacro("TLReleaseRibbonSelection",[folder.path,token,String(state),id],2)
    }
    func protectStateSelection() -> Bool {
        watching && (try? invoke("TLFocusStateCanvas",timeout:2)) == 1
    }
    func sendSelectionCommand(_ command:String,text:String,item:TimelineItem,state:Int,scene:TimelineScene) throws -> Bool {
        guard watching else { throw HostError("Select a timeline state before editing.") }
        let status = try runMacro("TLStateKeyboardCommand",[folder.path,scene.token,String(state),item.key,command,text],3)
        guard status == 1 || status == 2 else {
            throw HostError(failureText("PowerPoint could not apply this keyboard command to the selected object."))
        }
        return status == 1
    }
    func nativeShapeIsSelected(_ id:String) -> Bool {
        watching && (try? runMacro("TLIsStateShapeSelected",[folder.path,id],2)) == 1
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
    func exportPDF(document:String) throws -> StatePDF {
        let resultFile = folder.appendingPathComponent("pdf-result.tsv")
        if FileManager.default.fileExists(atPath:resultFile.path) { try FileManager.default.removeItem(at:resultFile) }
        defer { try? FileManager.default.removeItem(at:resultFile) }
        let status = try runMacro("TLExportPDFForMac",[folder.path,document],3600)
        return try StatePDF.read(record:readUTF8(resultFile),in:folder,status:status)
    }

    func startNativeSteps() throws {
        guard try invoke("TLLiveSteps",timeout:5) == 1 else {
            throw HostError(failureText("PowerPoint could not follow the slide’s native animations."))
        }
        followingSteps = true
    }

    func nativeSteps() -> NativeStepStatus? {
        guard let data = try? readUTF8(folder.appendingPathComponent("live-steps.tsv")) else { return nil }
        return NativeStepStatus.parse(data)
    }

    func checkNativeText() throws -> Bool {
        try invoke("TLCheckNativeText",timeout:2) == 1
    }

    func hasMarker(_ name: String) -> Bool {
        FileManager.default.fileExists(atPath:folder.appendingPathComponent(name).path)
    }
    func watchEnded(on key:String) -> Bool {
        guard hasMarker("insert-navigated") else { return false }
        if case .editing(let steps) = nativeSteps(), steps.key == key, steps.watchedClick >= 0 { return false }
        return true
    }
    func placementMarkers(edit:PreviewUpdate.NativeEdit?) -> PlacementMarkers {
        func stamp(_ name:String)->PlacementMarkers.Stamp? {
            guard let a=try? FileManager.default.attributesOfItem(atPath:folder.appendingPathComponent(name).path),
                  let date=a[.modificationDate] as? Date,let n=a[.systemFileNumber] as? NSNumber else {return nil}
            return .init(modified:date,inode:n.uint64Value)
        }
        return PlacementMarkers(shape:edit == .placedShapes ? stamp("insert-native-edit") : nil,
                                settled:stamp("insert-native-settled"))
    }
    func caretBounds(for key:String) -> CGRect? {
        guard let line = try? readUTF8(folder.appendingPathComponent("insert-caret-bounds")) else { return nil }
        let fields = line.split(separator:"\t",omittingEmptySubsequences:false)
        guard fields.count == 6, String(fields[0])+"\t"+String(fields[1]) == key,
              let values = try? fields[2...5].map(finite), values[2] > 0, values[3] > 0 else { return nil }
        return CGRect(x:values[0],y:values[1],width:values[2],height:values[3])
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

    // A begin is acknowledged by a native watch on this exact slide and click.
    // PowerPoint can deliver a window activation between begin and publication.
    func armedFrame(scene:TimelineScene,state:Int,entrance:Int,geometry:HostGeometry) throws -> ReadyFrame {
        func confirmed(_ status:NativeStepStatus?) -> ReadyFrame? {
            guard case .editing(let steps) = status, steps.key == geometry.key,
                  steps.lastClick == scene.states.count - 1, steps.watchedClick == state else { return nil }
            return ReadyFrame(scene:scene,geometry:geometry,state:state,steps:steps)
        }
        try beginInsertion(scene:scene,state:state,entrance:entrance)
        if !hasMarker("insert-navigated"), let frame = confirmed(nativeSteps()) { return frame }
        try startNativeSteps()
        let fresh = nativeSteps()
        if let frame = confirmed(fresh) { return frame }
        if case .editing(let steps) = fresh, steps.key == geometry.key, steps.watchedClick == -1,
           steps.lastClick == scene.states.count - 1, try self.geometry()?.key == geometry.key {
            try beginInsertion(scene:scene,state:state,entrance:entrance)
            if let frame = confirmed(nativeSteps()) { return frame }
        }
        throw HostError("PowerPoint changed the active slide or click before editing was ready.")
    }

    func finishInsertion() throws -> EditResult {
        guard watching else { return .clean }
        // TLFinishInsert is scoped to this folder and is idempotent after a
        // native navigation. It can return the saved result of a released watch.
        if try invoke("TLFinishInsert",timeout:15) != 1 {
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

// One direct state selection owns at most one unmodified Delete gesture. Key
// repeats and the matching key-up belong to the same consumed press.
struct DeleteKeyFilter {
    enum Action: Equatable { case pass, cancel, choose, cut, suppress }
    var armed = true
    private(set) var held: Int64?
    private var awaitingChoice = false
    private var releaseAction: Action = .suppress

    init(armed:Bool = true) { self.armed = armed }

    mutating func route(_ type:CGEventType, code:Int64 = 0, flags:CGEventFlags = [],
                        repeating:Bool = false, cutKey:Bool = false, valid:() -> Bool) -> Action {
        if held == code {
            if type == .keyUp {
                held = nil
                if armed && !awaitingChoice && releaseAction != .suppress {
                    awaitingChoice = true
                    return releaseAction
                }
                return .suppress
            }
            if type == .keyDown && repeating { return .suppress }
        }
        guard armed else { return .pass }
        if type == .keyUp { return .pass }
        let modifiers = flags.intersection([.maskShift,.maskControl,.maskAlternate,.maskCommand])
        let isCut = modifiers == .maskCommand && (code == 7 || cutKey)
        guard type == .keyDown, (code == 51 || code == 117 || isCut), !repeating,
              (awaitingChoice || valid()) else { armed = false; return .cancel }
        held = code
        releaseAction = isCut ? .cut : (modifiers.isEmpty ? .choose : .suppress)
        return .suppress
    }
}

private func nativeTextFieldHasFocus(_ app:AXUIElement) -> Bool {
    var focused: CFTypeRef?
    guard AXUIElementCopyAttributeValue(app,kAXFocusedUIElementAttribute as CFString,&focused) == .success,
          let focused, CFGetTypeID(focused) == AXUIElementGetTypeID() else { return false }
    var value: CFTypeRef?
    let field = focused as! AXUIElement
    guard AXUIElementCopyAttributeValue(field,kAXRoleAttribute as CFString,&value) == .success,
          let role = value as? String else { return false }
    return [kAXTextFieldRole,kAXTextAreaRole,kAXComboBoxRole].contains(role)
}

private final class PowerPointDeleteTap {
    private var filter = DeleteKeyFilter()
    private var port: CFMachPort?
    private var source: CFRunLoopSource?
    private var valid: () -> Bool = { false }
    private var choose: (Bool) -> Void = { _ in }
    private var invalidate: () -> Void = {}

    func arm(pid:pid_t,valid:@escaping () -> Bool,choose:@escaping (Bool) -> Void,invalidate:@escaping () -> Void) -> Bool {
        disarm()
        guard AXIsProcessTrusted(), filter.held == nil else { return false }
        let mask = [CGEventType.keyDown,.keyUp,.leftMouseDown,.rightMouseDown,.otherMouseDown].reduce(CGEventMask(0)) {
            $0 | (CGEventMask(1) << $1.rawValue)
        }
        guard let port = CGEvent.tapCreateForPid(pid:pid,place:.headInsertEventTap,options:.defaultTap,eventsOfInterest:mask,
            callback:{ _,type,event,context in
                guard let context else { return Unmanaged.passUnretained(event) }
                return Unmanaged<PowerPointDeleteTap>.fromOpaque(context).takeUnretainedValue().receive(type,event)
            },userInfo:Unmanaged.passUnretained(self).toOpaque()) else { return false }
        self.port = port
        self.valid = valid; self.choose = choose; self.invalidate = invalidate
        filter = DeleteKeyFilter()
        let source = CFMachPortCreateRunLoopSource(nil,port,0)
        self.source = source
        CFRunLoopAddSource(CFRunLoopGetMain(),source,.commonModes)
        CGEvent.tapEnable(tap:port,enable:true)
        return true
    }

    private func receive(_ type:CGEventType,_ event:CGEvent) -> Unmanaged<CGEvent>? {
        if type == .tapDisabledByTimeout || type == .tapDisabledByUserInput {
            let lost = invalidate
            stop()
            DispatchQueue.main.async(execute:lost)
            return Unmanaged.passUnretained(event)
        }
        let key = (type == .keyDown || type == .keyUp) ? event.getIntegerValueField(.keyboardEventKeycode) : -1
        let cutKey = type == .keyDown && event.flags.contains(.maskCommand) &&
            NSEvent(cgEvent:event)?.charactersIgnoringModifiers?.lowercased() == "x"
        let action = filter.route(type,code:key,flags:event.flags,
            repeating:type == .keyDown && event.getIntegerValueField(.keyboardEventAutorepeat) != 0,cutKey:cutKey,valid:valid)
        switch action {
        case .pass: return Unmanaged.passUnretained(event)
        case .cancel:
            let lost = invalidate
            disarm()
            DispatchQueue.main.async(execute:lost)
            return Unmanaged.passUnretained(event)
        case .choose,.cut:
            let handler = choose
            DispatchQueue.main.async { handler(action == .cut) }
            return nil
        case .suppress:
            if !filter.armed && filter.held == nil { stop() }
            return nil
        }
    }

    func disarm() {
        filter.armed = false
        if filter.held == nil { stop() }
    }
    func stop() {
        if let source { CFRunLoopRemoveSource(CFRunLoopGetMain(),source,.commonModes) }
        if let port { CFMachPortInvalidate(port) }
        source = nil; port = nil
        filter = DeleteKeyFilter(armed:false)
        valid = { false }; choose = { _ in }; invalidate = {}
    }
    deinit { stop() }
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
    private var nativeRefreshScheduled = false
    private var renderedState = 0
    private var nativeWindow: PowerPointWindow?
    private var previewWindow: PowerPointWindow?
    private var geometryInput: (clicks:UInt32,scrolls:UInt32)?
    private var attachedWindowID: Int?
    private var drawScope:PlacementWatch?
    private var hostProcess: NSRunningApplication?
    private let deleteTap = PowerPointDeleteTap()
    private var deleteTicket = UUID()
    private var ribbonSelection: (token:String,state:Int,id:String)?
    private var selectionInputCount = 0
    private var typingSelection: UUID?
    private var request = UUID()
    private var recoveredLostWatch = false
    private var queuedState: Int?
    private var pendingNotice: String?
    private let initialMaster = TimelineScene(token:"",size:CGSize(width:16,height:9),master:nil,
        states:[TimelineState(index:0,title:"View states",image:nil,items:[])],background:.white,backgroundImage:nil)
    private var timer: Timer?
    private var ribbonMonitor: Any?
    private var drawingMenuObserver: DrawingMenuObserver?
    private var drawingProbe = DrawingProbeQueue()
    private var lastDrawingKeys: UInt32?
    private var keyboardDrawingInput: DrawingInput?
    private var drawingCancelTimer: Timer?
    private let drawingQueries = DispatchQueue(label:"local.slideflow.drawing-command",qos:.userInitiated)
    // Only touched on drawingQueries. Menus often disappear before mouse-up.
    private var pressedDrawingControl: DrawingPress?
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
    private var pdfPending = false
    private var pdfActive = false
    private var pdfOnly = false
    private var expectedPDFDocument:String?
    private var pdfPicker:NSSavePanel?
    private var pdfProgress:NSPanel?
    private var systemQuitRequested = false
    private var wasForeground = false
    private var lastDisplayedFrame: CGRect {
        nativeWindow?.frame ?? geometry.map { $0.frames(slideSize:scene?.size ?? CGSize(width:16,height:9)).window }
            ?? (NSScreen.main?.visibleFrame ?? .zero)
    }

    func applicationDidFinishLaunching(_ notification: Notification) {
        ui.onDrawingArmChanged = { [weak self] armed in
            guard let self else { return }
            self.drawScope = nil
            guard armed, let bridge=self.bridge,let id=self.attachedWindowID,let key=self.geometry?.key else { return }
            self.drawScope = PlacementWatch(window:id,click:self.current,key:key,ticket:self.request,initial:bridge.placementMarkers(edit:bridge.nativeEdit))
        }
        ui.onDrawingSurface = { [weak self] point in self?.drawingSurface(at:point) ?? .other }
        ui.onState = { [weak self] in self?.changeState($0) }
        ui.onClose = { [weak self] in self?.close() }
        ui.onMove = { [weak self] state, item, point in self?.move(state:state,item:item,target:point) }
        ui.onObjectClick = { [weak self] state, item in self?.selectObject(state:state,item:item) }
        ui.onClearSelection = { [weak self] state in self?.selectObject(state:state,item:nil) }
        ui.onAppend = { [weak self] in self?.append() }
        ui.onKeyboardDeleteInvalidated = { [weak self] in self?.invalidateDeleteKey() }
        ui.onNativeObjectSelection = { [weak self] state,item in self?.selectObject(state:state,item:item,explicitNative:true) }
        ui.onSelectionCommand = { [weak self] state,item,command,text in
            self?.selectionCommand(state:state,item:item,command:command,text:text)
        }
        ui.onHide = { [weak self] state, item, kind in
            self?.author(state:state,item:item,kind:kind,preset:AnimationDefaults.current.exit)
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
        start()
    }

    // Used on the main thread before and after each asynchronous read.
    private func drawingInput() -> DrawingInput? {
        guard current >= 0, !nativeEditing, !closing, liveStatus != .showing,
              let id = attachedWindowID, let app = ppt,
              NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier else { return nil }
        let source = CGEventSourceStateID.combinedSessionState
        return DrawingInput(ticket:request,window:id,state:current,
            clicks:CGEventSource.counterForEventType(source,eventType:.leftMouseDown),
            keys:CGEventSource.counterForEventType(source,eventType:.keyDown))
    }

    private func confirmDrawingTool(_ input:DrawingInput,retries:Int = 3) {
        guard drawingInput() == input, !ui.hasStateDrag, !ui.awaitingNativePlacement,
              let app = ppt else { return }
        if working { drawingProbe.pending = input; return }
        guard NSEvent.pressedMouseButtons == 0,
              let editor = PowerPointWindow.visible(for:app,attachedTo:input.window), editor.id == input.window else {
            if retries > 0 {
                DispatchQueue.main.asyncAfter(deadline:.now()+0.045) { [weak self] in self?.confirmDrawingTool(input,retries:retries-1) }
            }
            return
        }
        if !wasForeground || nativeWindow != editor {
            nativeWindow = editor
            wasForeground = true
            display()
        }
        ui.setNativeDrawingToolActive(true,confirmed:true)
        // Without Accessibility, AppKit can withhold global key events. Watch the
        // aggregate count while the tool is armed so Escape can reclaim the canvas.
        drawingCancelTimer?.invalidate()
        let timer = Timer(timeInterval:1.0/60,repeats:true) { [weak self] timer in
            guard let self, self.ui.awaitingNativePlacement, !self.closing else { timer.invalidate(); return }
            guard NSEvent.pressedMouseButtons == 0 else { return }
            if CGEventSource.counterForEventType(.combinedSessionState,eventType:.keyDown) != input.keys {
                self.ui.setNativeDrawingToolActive(false)
                timer.invalidate()
            }
        }
        RunLoop.main.add(timer,forMode:.common)
        drawingCancelTimer = timer
    }

    private func runDrawingProbe() {
        guard let pending = drawingProbe.pending, let bridge else { return }
        let idle = !working && !ui.awaitingNativePlacement && !ui.hasStateDrag && NSEvent.pressedMouseButtons == 0
        let currentInput = drawingInput()
        let sameEditor = idle && currentInput == pending && ppt.flatMap {
            PowerPointWindow.visible(for:$0,attachedTo:pending.window)
        }?.id == pending.window
        guard let input = drawingProbe.take(current:currentInput,ready:sameEditor) else { return }
        operations.async {
            let available = DispatchQueue.main.sync {
                self.drawingInput() == input && !self.working && !self.ui.hasStateDrag &&
                    !self.ui.awaitingNativePlacement && NSEvent.pressedMouseButtons == 0
            }
            let pressed = available && bridge.drawingToolIsPressed()
            DispatchQueue.main.async {
                self.drawingProbe.checking = false
                if !available, self.drawingProbe.pending == nil, self.drawingInput() == input {
                    self.drawingProbe.pending = input
                }
                if pressed { self.confirmDrawingTool(input) }
                if available { self.runDrawingProbe() }
            }
        }
    }

    private func inspectDrawingKeyboard() {
        let source = CGEventSourceStateID.combinedSessionState
        let keys = CGEventSource.counterForEventType(source,eventType:.keyDown)
        let changed = lastDrawingKeys.map { $0 != keys } == true
        lastDrawingKeys = keys
        guard changed || keyboardDrawingInput != nil else { runDrawingProbe(); return }
        guard let bridge, let input = drawingInput(), !ui.hasStateDrag, !ui.awaitingNativePlacement,
              !bridge.hasMarker("insert-native-caret"), bridge.nativeEdit != .text else {
            keyboardDrawingInput = nil
            return
        }
        if changed { keyboardDrawingInput = input }
        guard keyboardDrawingInput == input else { keyboardDrawingInput = nil; runDrawingProbe(); return }
        if CGEventSource.secondsSinceLastEventType(source,eventType:.keyDown) > 0.18 {
            keyboardDrawingInput = nil
            drawingProbe.pending = input
        }
        runDrawingProbe()
    }

    private func observeNativeDrawingTool() {
        guard ribbonMonitor == nil, let pid = ppt?.processIdentifier else { return }
        let ax = AXUIElementCreateApplication(pid)
        AXUIElementSetMessagingTimeout(ax,0.12)
        let source = CGEventSourceStateID.combinedSessionState
        lastDrawingKeys = CGEventSource.counterForEventType(source,eventType:.keyDown)
        func armWhenConfirmed(_ query:@escaping () -> Bool) {
            guard let input = drawingInput() else { return }
            drawingQueries.async { [weak self] in
                if query() { DispatchQueue.main.async { self?.confirmDrawingTool(input) } }
            }
        }

        // Standard macOS menus provide committed commands for mouse and keyboard.
        // Custom Office galleries can instead expose a leaf only while it is pressed.
        var registeredMenu = false
        func registerMenuIfTrusted() {
            guard !registeredMenu, AXIsProcessTrusted() else { return }
            registeredMenu = true
            drawingMenuObserver = DrawingMenuObserver(pid:pid,app:ax) { element in
                armWhenConfirmed { DrawingElement(element)?.isPlacementCommand() == true }
            }
        }
        registerMenuIfTrusted()
        ribbonMonitor = NSEvent.addGlobalMonitorForEvents(matching:[.leftMouseDown,.leftMouseUp]) { [weak self] event in
            guard let self, let input = self.drawingInput(), !self.ui.hasStateDrag, !self.ui.awaitingNativePlacement,
                  let point = event.cgEvent?.location else { return }
            // A global mouse release reached PowerPoint (local state-canvas gestures
            // are handled by AppKit). Query once even if AX cannot read the gallery.
            if event.type == .leftMouseUp {
                self.lastDrawingKeys = input.keys
                self.drawingProbe.pending = input
                self.runDrawingProbe()
            }
            guard AXIsProcessTrusted(), !self.working else { return }
            registerMenuIfTrusted()
            let press = DrawingPress(point:point,click:CGEventSource.counterForEventType(source,eventType:.leftMouseDown),
                                     keys:CGEventSource.counterForEventType(source,eventType:.keyDown),ticket:self.request)
            if event.type == .leftMouseDown {
                self.drawingQueries.async {
                    let hit = DrawingElement.at(point,app:ax)
                    self.pressedDrawingControl = hit?.isPlacementCommand() == true ? press : nil
                }
                return
            }
            armWhenConfirmed {
                let pressed = self.pressedDrawingControl
                self.pressedDrawingControl = nil
                let hit = DrawingElement.at(point,app:ax)?.actionable()
                if let hit, DrawingCommand.checkedTextBox(hit.control) { return true }
                // A dismissed choice counts only at the physical release of that same click.
                // A drag out of a menu item, a remaining submenu, and Escape do not arm placement.
                guard let hit, pressed?.matches(press) == true else { return false }
                return !hit.isPlacementCommand()
            }
        }
    }
    func application(_ application: NSApplication, open urls: [URL]) {
        for url in urls {
            guard ["pptimeline","slideflow-timeline"].contains(url.scheme?.lowercased() ?? "") else { continue }
            switch url.host?.lowercased() {
            case "export-pdf":
                if pdfPending || pdfActive { pdfPicker?.makeKeyAndOrderFront(nil); continue }
                pdfOnly = !prepared
                pdfPending = true
                expectedPDFDocument = URLComponents(url:url,resolvingAgainstBaseURL:false)?.queryItems?.first { $0.name == "document" }?.value
                if prepared { beginRequestedPDF() }
                else if started && !working { start() }
            case "open":
                if !pdfActive && !pdfPending { DispatchQueue.main.async { self.reopen() } }
            default: break
            }
        }
    }
    func applicationShouldHandleReopen(_ sender:NSApplication, hasVisibleWindows flag:Bool) -> Bool {
        if !pdfPending && !pdfActive { reopen() }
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
        if !pdfOnly { setMessage("Connecting to PowerPoint…") }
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
                    self.observeNativeDrawingTool()
                    self.observeMarkers(in:bridge.folder)
                    self.startTimer()
                    self.tick()
                }
            } catch {
                DispatchQueue.main.async {
                    guard !self.closing else { return }
                    self.working = false
                    if self.pdfPending {
                        self.pdfPending = false
                        self.finishPDF(error:error)
                    } else { self.setMessage(self.readable(error)) }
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
            invalidateDeleteKey()
            deleteTap.stop()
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

    private func drawingScopeMatches(_ status:NativeStepStatus?) -> Bool {
        drawScope?.matches(window:attachedWindowID,key:geometry?.key,click:current,ticket:request,status:status) == true
    }
    private func drawingSurface(at point:CGPoint) -> DrawingInputSurface {
        guard let app=ppt,let scope=drawScope,NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier,
              drawingScopeMatches(bridge?.nativeSteps()),!closing else { return .other }
        if PowerPointWindow.drawingPicker(for:app,attachedTo:scope.window) { return .picker }
        guard PowerPointWindow.visible(for:app,attachedTo:scope.window)?.id == scope.window else { return .other }
        // The application menu bar can be on a different display from the slide.
        if NSScreen.screens.contains(where:{$0.frame.contains(point) && point.y >= $0.frame.maxY-NSStatusBar.system.thickness}) { return .picker }
        return nativeWindow?.frame.contains(point) == true ? .editor : .other
    }

    private func checkMarkers() {
        guard !pdfActive, prepared, !closing, !working, let bridge else { return }
        if let notice = bridge.takeAnimationNotice() { ui.showNotice(notice) }
        // A marker may outlive the event which wrote it. The live record
        // identifies the slide and distinguishes an unarmed watch from a
        // deleted click. Its atomic replacement can briefly leave no record.
        let status = bridge.nativeSteps()
        if drawScope != nil, let status, !drawingScopeMatches(status) { ui.setNativeDrawingToolActive(false) }
        if current >= 0, bridge.hasMarker("insert-navigated"), let status,
           status != liveStatus { updateNativeSteps(status); return }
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
            if let scope=drawScope, drawingScopeMatches(status), NSEvent.pressedMouseButtons & 1 == 0,
               bridge.placementMarkers(edit:edit).finished(since:scope.initial) {
                ui.setNativeDrawingToolActive(false)
            }
            ui.setCaretBounds(edit == .text ? geometry.flatMap { bridge.caretBounds(for:$0.key) } : nil)
            previewUpdate.observe(edit:edit,settled:settled)
            scheduleNativeRefresh()
            if previewUpdate.editing && !nativeEditing {
                ui.flushSelectionText()
                // Release the keyboard after Office has committed every input
                // captured by this responder, so native typing cannot overtake it.
                if selectionInputCount == 0 {
                    nativeEditing = true
                    ui.showNativeEditing()
                }
            } else if nativeEditing && !previewUpdate.editing {
                if edit == nil && !settled { previewUpdate.invalidate() }
                nativeEditing = false
                display()
            }
        }
        guard let status, liveStatus != status else { return }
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
                    } else if steps.key == geometry?.key {
                        if steps.watchedClick == -1, !recoveredLostWatch, steps.matches(renderedSteps),
                           foreground, let app = ppt, let window = nativeWindow,
                           PowerPointWindow.visible(for:app,attachedTo:window.id)?.id == window.id {
                            recoveredLostWatch = true
                            // The native bridge checks the document and token again before arming.
                            frameAction(.select(current))
                            return
                        }
                        pendingNotice = "PowerPoint released this timeline state. Select the click again to edit it."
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
        if pdfPending { beginRequestedPDF(); return }
        if pdfActive { return }
        inspectDrawingKeyboard()
        guard let app = ppt else { terminate(); return }
        guard foreground else {
            if wasForeground || ui.awaitingNativePlacement || ui.drawingPickerSuspended { ui.hide() }
            wasForeground = false
            return
        }
        if working {
            // A native render or add-in load can open a modal sheet while an
            // Apple event is outstanding. Leave its controls accessible.
            if wasForeground, PowerPointWindow.visible(for:app,attachedTo:attachedWindowID) == nil {
                wasForeground = false
                ui.hide()
            }
            return
        }
        checkMarkers()
        if working || liveStatus == .showing || (current >= 0 && bridge.hasMarker("insert-show")) { return }
        let previous = nativeWindow
        nativeWindow = PowerPointWindow.visible(for:app,attachedTo:attachedWindowID)
        func pickerBelongsToState(_ window:Int) -> Bool {
            guard window == attachedWindowID, current >= 0, let geometry,
                  case .editing(let steps) = bridge.nativeSteps(), steps.key == geometry.key,
                  steps.watchedClick == current else { return false }
            return drawScope == nil || drawingScopeMatches(.editing(steps))
        }
        if (nativeWindow == nil || ui.drawingPickerSuspended), ui.canKeepStateBehindPicker,
           let id=attachedWindowID, pickerBelongsToState(id), PowerPointWindow.drawingPicker(for:app,attachedTo:id) {
            ui.suspendForDrawingPicker(); wasForeground=false; return
        }
        guard let window = nativeWindow else {
            if wasForeground || ui.drawingPickerSuspended { ui.hide() }
            wasForeground = false
            return
        }
        if ui.drawingPickerSuspended {
            if pickerBelongsToState(window.id) { ui.resumeDrawingAfterPicker() }
            else { ui.hide() }
            wasForeground = false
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
        guard !checkingText, !ui.awaitingNativePlacement, current >= 0, let key = geometry?.key,
              NSEvent.pressedMouseButtons == 0, NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier
            else { return }
        let editingText = bridge.nativeEdit == .text
        guard editingText || bridge.hasMarker("insert-native-caret") else { return }
        let source = CGEventSourceStateID.combinedSessionState
        let age = CGEventSource.secondsSinceLastEventType(source,eventType:.keyDown)
        let count = CGEventSource.counterForEventType(source,eventType:.keyDown)
        let clickAge = editingText ? CGEventSource.secondsSinceLastEventType(source,eventType:.leftMouseUp) : .infinity
        let clicks = CGEventSource.counterForEventType(source,eventType:.leftMouseUp)
        // After a missed native selection event, Escape or a click can leave a
        // stale text marker. Check again after the gesture, including new text boxes.
        guard (!editingText || min(age,clickAge) > 0.25),
              caretActivity.claim(armed:true,keyAge:age,eventCount:count,clickAge:clickAge,clickCount:clicks,editingText:editingText) else { return }
        let ticket = request
        checkingText = true
        operations.async {
            let stillCurrent = DispatchQueue.main.sync {
                self.request == ticket && !self.closing && !self.working &&
                self.current >= 0 && self.geometry?.key == key && NSEvent.pressedMouseButtons == 0 &&
                NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier &&
                PowerPointWindow.visible(for:app,attachedTo:window.id)?.id == window.id
            }
            var checked = false
            if stillCurrent, (bridge.hasMarker("insert-native-caret") || bridge.nativeEdit == .text),
               !bridge.watchEnded(on:key), !bridge.hasMarker("insert-show") {
                // Deselecting the range also compares the final text if PowerPoint
                // was busy and could not service the optional first-change probe.
                checked = (try? bridge.checkNativeText()) == true
            }
            let completed = checked
            DispatchQueue.main.async {
                self.checkingText = false
                if !completed { self.caretActivity.retry() }
                self.checkMarkers()
            }
        }
    }

    private var remainingQuietTime: TimeInterval {
        let source = CGEventSourceStateID.combinedSessionState
        return previewUpdate.remainingQuietTime(
            keyAge:CGEventSource.secondsSinceLastEventType(source,eventType:.keyDown),
            mouseUpAge:CGEventSource.secondsSinceLastEventType(source,eventType:.leftMouseUp))
    }

    // A native completion marker can arrive between host ticks. Refresh the
    // numbered frame as soon as the native gesture and text input are quiet.
    private func scheduleNativeRefresh() {
        guard previewUpdate.hasCompletedNativeEdit, !nativeRefreshScheduled, !working, foreground,
              !ui.hasStateDrag, !ui.awaitingNativePlacement, NSEvent.pressedMouseButtons == 0 else { return }
        nativeRefreshScheduled = true
        let ticket = request
        DispatchQueue.main.asyncAfter(deadline:.now() + remainingQuietTime + 0.02) { [weak self] in
            guard let self else { return }
            defer { self.nativeRefreshScheduled = false }
            if self.request == ticket, self.previewUpdate.hasCompletedNativeEdit, !self.working { self.tick() }
        }
    }

    private func mayRestore(in window:PowerPointWindow,app:NSRunningApplication) -> Bool {
        return foreground && !ui.hasStateDrag && !ui.awaitingNativePlacement && !app.isTerminated &&
            NSEvent.pressedMouseButtons == 0 && remainingQuietTime == 0 &&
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
                }), bridge.nativeEdit != .text, !bridge.watchEnded(on:key),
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
        guard !inspecting, !ui.awaitingNativePlacement, Date() >= nextCount, case .editing(let steps) = liveStatus,
              NSEvent.pressedMouseButtons == 0 else { return }
        let ticket = request
        let expectedShapes = current >= 0 && !nativeEditing && !previewUpdate.needsArtwork &&
            geometry?.key == steps.key ? geometry?.shapeCount : nil
        // Zoom, the thumbnail splitter, and opening the native Animation Pane
        // move the slide without resizing its document window. Recheck geometry
        // once after pointer activity in an idle editor; do not export artwork.
        let input = Self.geometryEventCounts()
        let checkGeometry = current >= 0 && !nativeEditing && !previewUpdate.needed &&
            geometryInput.map { $0 != input } == true && nativeWindow.map { window in
                ppt.map { mayRestore(in:window,app:$0) } ?? false
            } == true
        inspecting = true
        nextCount = Date().addingTimeInterval(0.75)
        operations.async {
            func sameEditor() -> Bool {
                self.request == ticket && !self.working && !self.closing &&
                    !self.ui.hasStateDrag && !self.ui.awaitingNativePlacement &&
                    self.liveStatus == .editing(steps) && self.nativeWindow?.id == windowID &&
                    NSWorkspace.shared.frontmostApplication?.processIdentifier == pid
            }
            let result = Result { () throws -> Void in
                guard DispatchQueue.main.sync(execute:sameEditor) else { return }
                let pending = bridge.hasMarker("metadata-pending")
                let observed = pending ? steps.effects : try PowerPointCall.count(.effects,processIdentifier:pid)
                let shapes = expectedShapes.flatMap { _ in try? PowerPointCall.count(.shapes,processIdentifier:pid) }
                if checkGeometry, DispatchQueue.main.sync(execute:{
                    guard sameEditor(), !self.nativeEditing, let window = self.nativeWindow, let app = self.ppt else { return false }
                    return self.mayRestore(in:window,app:app) && Self.geometryEventCounts() == input
                }), let updated = try? bridge.geometry(), updated.key == steps.key {
                    DispatchQueue.main.sync {
                        guard sameEditor(), !self.nativeEditing, !self.ui.awaitingNativePlacement,
                              Self.geometryEventCounts() == input else { return }
                        self.geometryInput = input
                        if self.geometry?.paper != updated.paper || self.geometry?.window != updated.window {
                            if let prior = self.geometry?.shapeCount, let observed = updated.shapeCount, prior != observed {
                                self.previewUpdate.invalidate()
                            }
                            self.geometry = updated
                            self.previewWindow = self.nativeWindow
                            self.display()
                        }
                    }
                }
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
        guard foreground, liveStatus != .showing else { ui.hide(); return }
        guard let window = nativeWindow else { if !ui.drawingPickerSuspended { ui.hide() }; return }
        if current < 0 {
            ui.present(scene:outline ?? scene ?? initialMaster,state:-1,slideFrame:.zero,windowFrame:window.frame)
        } else if let scene, let geometry {
            let rects = geometry.frames(slideSize:scene.size)
            let base = previewWindow?.frame ?? window.frame
            let dx = window.frame.minX - base.minX, dy = window.frame.minY - base.minY
            let screenTop = NSScreen.screens.first?.frame.maxY ?? geometry.window.maxY
            let nativePaper = CGRect(x:geometry.paper.minX+dx,y:screenTop-geometry.paper.maxY+dy,
                                     width:geometry.paper.width,height:geometry.paper.height)
            ui.setNativePaperFrame(nativePaper)
            ui.setBackdropFrame(rects.backdrop?.offsetBy(dx:dx,dy:dy))
            if nativeEditing {
                ui.setCaretBounds(bridge?.caretBounds(for:geometry.key))
                ui.presentNative(scene:outline ?? scene,state:current,windowFrame:window.frame)
            } else {
                ui.present(scene:scene,state:renderedState,slideFrame:rects.paper.offsetBy(dx:dx,dy:dy),windowFrame:window.frame)
            }
        }
        if let text = pendingNotice {
            pendingNotice = nil
            ui.showNotice(text)
        }
        runDrawingProbe()
    }

    private static func geometryEventCounts() -> (clicks:UInt32,scrolls:UInt32) {
        let source = CGEventSourceStateID.combinedSessionState
        return (CGEventSource.counterForEventType(source,eventType:.leftMouseUp),
                CGEventSource.counterForEventType(source,eventType:.scrollWheel))
    }

    private func changeState(_ target:Int) {
        guard !closing else { return }
        ui.setNativeDrawingToolActive(false)
        recoveredLostWatch = false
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

    private func invalidateDeleteKey() {
        deleteTicket = UUID()
        deleteTap.disarm()
        if let previous = ribbonSelection, let bridge {
            ribbonSelection = nil
            operations.async {
                bridge.releaseRibbonSelection(token:previous.token,state:previous.state,id:previous.id)
            }
        }
    }

    private func selectionCommand(state:Int,item:TimelineItem,command:String,text:String) {
        guard !working, !closing, !nativeEditing, current == state,
              renderedState == state, ui.keyboardSelectionTarget?.key == item.key,
              let scene, let bridge, foreground else { return }
        let deleting = command == "backspace" || command == "forwardDelete"
        if (deleting || command == "cut") && state == 0 && typingSelection != deleteTicket {
            ui.showNotice("Choose a numbered click to give this object an exit, or delete it in Master.")
            return
        }
        if deleting, typingSelection != deleteTicket {
            ui.requestKeyboardDelete(state:state,item:item)
            return
        }
        let nudge = ["left":CGPoint(x:-1,y:0), "right":CGPoint(x:1,y:0),
                     "up":CGPoint(x:0,y:-1), "down":CGPoint(x:0,y:1)]
        if let offset = nudge[command] {
            move(state:state,item:item,target:CGPoint(x:item.rect.minX+offset.x,y:item.rect.minY+offset.y))
            return
        }
        if command == "unsupported" {
            ui.showNotice("For other PowerPoint shortcuts, right-click the shape and choose Select in PowerPoint.")
            return
        }
        // Keep accepting AppKit text until the first insertion has established
        // the native caret. The serial Office queue preserves rapid keystrokes.
        let ticket = request, selection = deleteTicket
        let nativeCommand: String
        if command == "type" || command == "editText" {
            nativeCommand = command == "type" && typingSelection == selection ? "appendText" : command
            typingSelection = selection
        } else {
            nativeCommand = command == "cut" ? "copy" : command
        }
        selectionInputCount += 1
        operations.async {
            let current = DispatchQueue.main.sync {
                !self.closing && !self.working && self.foreground && self.request == ticket && self.current == state &&
                    (self.deleteTicket == selection || ((nativeCommand == "appendText" || deleting) && self.nativeEditing))
            }
            let result = Result { try current && bridge.sendSelectionCommand(nativeCommand,text:text,item:item,state:state,scene:scene) }
            DispatchQueue.main.async {
                if current && self.deleteTicket == selection { self.ui.flushSelectionText() }
                self.selectionInputCount -= 1
                guard current, !self.closing, self.request == ticket, self.current == state else { return }
                switch result {
                case .success(let nativeInputReady):
                    guard self.deleteTicket == selection else { return }
                    if command == "cut" {
                        self.ui.requestKeyboardDelete(state:state,item:item)
                        if self.ui.keyboardDeleteTarget?.key == item.key {
                            self.selectObject(state:state,item:item)
                        }
                    }
                    else if nativeInputReady && self.selectionInputCount == 0 && command != "copy" && command != "save" {
                        self.ui.invalidateKeyboardDeleteSelection()
                    }
                case .failure(let error):
                    if self.typingSelection == selection { self.typingSelection = nil }
                    self.ui.showNotice(self.readable(error))
                }
            }
        }
    }

    private func selectObject(state:Int,item:TimelineItem?,explicitNative:Bool = false) {
        invalidateDeleteKey()
        guard !working, !closing, !nativeEditing, current == state, renderedState == state,
              let scene, let bridge else { return }
        // Using a palette menu can leave this accessory frontmost. Return
        // keyboard focus to the editor with the object selected by native ID.
        if NSApp.isActive, foreground {
            NSApp.deactivate()
            _ = ppt?.activate(options:[])
        }
        let ticket = request
        let selection = deleteTicket
        var protect = !explicitNative
        if !explicitNative, state >= 0, let item, item.movable, let window = attachedWindowID, let app = ppt {
            let ax = AXUIElementCreateApplication(app.processIdentifier)
            AXUIElementSetMessagingTimeout(ax,0.05)
            let valid = { [weak self] in
                guard let self else { return false }
                return self.deleteTicket == selection && self.request == ticket && !self.closing && !self.working &&
                    !self.nativeEditing && self.current == state && self.renderedState == state &&
                    self.scene?.token == scene.token && self.ui.keyboardDeleteTarget?.key == item.key &&
                    self.attachedWindowID == window && self.liveStatus != .showing && NSEvent.pressedMouseButtons == 0 &&
                    NSWorkspace.shared.frontmostApplication?.processIdentifier == app.processIdentifier
            }
            let attached = state > 0 && deleteTap.arm(pid:app.processIdentifier,valid:{
                valid() && !bridge.hasMarker("insert-native-caret") && bridge.nativeEdit != .text && !nativeTextFieldHasFocus(ax) &&
                    PowerPointWindow.visible(for:app,attachedTo:window)?.id == window
            },choose:{ [weak self] cut in
                guard let self, valid() else { return }
                // The key pair has been consumed. Confirm the actual native shape,
                // never a text caret or a different pane, before opening the picker.
                self.operations.async {
                    let selected = DispatchQueue.main.sync(execute:valid) && bridge.nativeShapeIsSelected(item.key)
                    DispatchQueue.main.async {
                        guard valid() else { return }
                        if selected {
                            if cut {
                                self.selectionCommand(state:state,item:item,command:"cut",text:"")
                            } else {
                                self.ui.requestKeyboardDelete(state:state,item:item)
                                if valid() { self.selectObject(state:state,item:item) }
                            }
                        }
                        else {
                            self.ui.invalidateKeyboardDeleteSelection()
                            self.ui.showNotice("PowerPoint’s selection changed. Click the object in the timeline again.")
                        }
                    }
                }
            },invalidate:{ [weak self] in
                if self?.deleteTicket == selection { self?.ui.invalidateKeyboardDeleteSelection() }
            })
            if attached {
                protect = false
            } else if ui.takeSelectionKeys() {
                // The state surface owns typing and Delete while the native
                // shape remains selected for PowerPoint's Animations ribbon.
                ribbonSelection = (scene.token,state,item.key)
                protect = false
            } else {
                ui.showNotice("Click the object to focus the state canvas, or right-click it and choose Delete Here.")
            }
        }
        let onlyInTimeline = protect
        let localKeyboard = ribbonSelection != nil
        operations.async {
            guard DispatchQueue.main.sync(execute:{
                self.deleteTicket == selection && self.request == ticket && !self.working && !self.closing && !self.nativeEditing &&
                self.current == state && self.scene?.token == scene.token && self.foreground
            }) else { return }
            do {
                // Focus can leave between mouse-up and the queued VBA call.
                let lostKeyboard = localKeyboard && !DispatchQueue.main.sync { self.ui.ownsSelectionKeys }
                if onlyInTimeline || lostKeyboard {
                    guard bridge.protectStateSelection() else {
                        throw HostError("PowerPoint still has keyboard focus. Use Delete Here to remove the object at this click.")
                    }
                } else { try bridge.selectObject(scene:scene,state:state,item:item,forRibbon:localKeyboard) }
            }
            catch {
                DispatchQueue.main.async {
                    guard self.deleteTicket == selection, self.request == ticket, !self.closing else { return }
                    self.invalidateDeleteKey()
                    self.ui.showNotice(self.readable(error))
                }
            }
        }
    }

    private func author(state:Int,item:TimelineItem,kind:String,preset:Int) {
        guard current == state, renderedState == state, state >= 0, !nativeEditing,
              !kind.hasPrefix("hide") || state > 0 else { return }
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
                guard let whereNow = try bridge.geometry(forStateSelection:true) else {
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
                    target = TimelinePresets.destinationClick(for:kind,at:state)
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
                    return try bridge.armedFrame(scene:resultScene,state:target,entrance:defaults.entrance,geometry:geo)
                } catch {
                    guard cached, !bridge.watching, requested(),
                          let latest = try bridge.geometry(), latest.key == whereNow.key else { throw error }
                    resultScene = try bridge.scene()
                    guard requested(), let fresh = try bridge.geometry(), fresh.key == whereNow.key else { return nil }
                    target = min(target,resultScene.states.count - 1)
                    return try bridge.armedFrame(scene:resultScene,state:target,entrance:defaults.entrance,geometry:fresh)
                }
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
                    recovered = try bridge.armedFrame(scene:restored,state:target,entrance:defaults.entrance,geometry:fresh)
                    notice = self.readable(error)
                } catch { /* The normal failure path can fall back to the active Master. */ }
            }
            let recoveredFrame = recovered
            let completed: ReadyFrame?
            if case .success(let frame) = result { completed = frame } else { completed = recoveredFrame }
            let removed: Bool
            if case .author(_,_,let kind,_) = action { removed = kind.hasPrefix("hide") } else { removed = false }
            // Establish a neutral slide-pane selection before exposing a numbered
            // preview without a keyboard grant, or after deleting its selected item.
            if let completed, requested(), bridge.nativeEdit != .text,
               (completed.state == 0 || removed || !AXIsProcessTrusted()), !bridge.protectStateSelection() {
                notice = "Use the object's Delete Here command. PowerPoint could not confirm an empty slide-canvas selection."
            }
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
                    if case .move(let state,let item,_) = action {
                        self.ui.resolveStateDrag()
                        self.ui.confirmMovedDeleteTarget(state:state,key:item.key)
                        if let selected=self.ui.keyboardDeleteTarget, selected.key == item.key {
                            self.selectObject(state:state,item:selected)
                        }
                    }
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
        liveStatus = .editing(frame.steps)
        outline = nil
        current = frame.state
        renderedState = frame.state
        previewUpdate = PreviewUpdate()
        nativeEditing = bridge.nativeEdit == .text
        nativeWindow = ppt.flatMap { PowerPointWindow.visible(for:$0,attachedTo:attachedWindowID) }
        previewWindow = nativeWindow
        geometryInput = Self.geometryEventCounts()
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
        queuedState = nil
        func presentMaster() {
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
        }
        guard settle, let bridge else { presentMaster(); return }
        // Keep the numbered canvas over its source until PowerPoint confirms
        // that subsequent native edits will no longer be assigned to its click.
        if clearScene { presentMaster() }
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
                    presentMaster()
                case .failure(let error):
                    self.nativeEditing = self.current >= 0 && bridge.nativeEdit == .text
                    self.pendingNotice = self.readable(error)
                    self.display()
                }
                self.selectQueuedState()
            }
        }
    }

    private func beginRequestedPDF() {
        guard pdfPending, prepared, !working, !closing, !ui.hasStateDrag, let bridge, let app=ppt else { return }
        pdfPending = false
        pdfActive = true
        let hint = expectedPDFDocument
        let pid = app.processIdentifier
        operations.async {
            let result = Result { () throws -> String in
                let document = try PowerPointCall.activeDocument(processIdentifier:pid)
                if let hint, hint != document { throw HostError("The active presentation changed. Choose Export timeline PDF in the presentation you want.") }
                return document
            }
            DispatchQueue.main.async {
                switch result {
                case .success(let doc): self.choosePDFDestination(document:doc,bridge:bridge,pid:pid)
                case .failure(let error): self.finishPDF(error:error)
                }
            }
        }
    }

    private func choosePDFDestination(document:String,bridge:PowerPointBridge,pid:pid_t) {
        guard !systemQuitRequested else { finishPDF(); return }
        let picker = NSSavePanel()
        pdfPicker = picker
        let remote = URL(string:document)
        let source = document.hasPrefix("/") ? URL(fileURLWithPath:document) : (remote?.scheme == nil ? nil : remote)
        let name = source?.lastPathComponent ?? (document as NSString).lastPathComponent
        picker.title = "Export timeline PDF"
        picker.message = "Save the final views and the views before content disappears in “" + name + "”."
        picker.nameFieldStringValue = (name as NSString).deletingPathExtension + " - Timeline.pdf"
        picker.allowedContentTypes = [.pdf]
        picker.canCreateDirectories = true
        if source?.isFileURL == true { picker.directoryURL = source?.deletingLastPathComponent() }
        NSApp.activate(ignoringOtherApps:true)
        picker.begin { response in
            self.pdfPicker = nil
            guard response == .OK, let url = picker.url, !self.systemQuitRequested else { self.finishPDF(); return }
            let hasAccess = url.startAccessingSecurityScopedResource()
            let destination:PDFDestination
            do { destination = try PDFDestination(url) }
            catch {
                if hasAccess { url.stopAccessingSecurityScopedResource() }
                self.finishPDF(error:error)
                return
            }
            self.showPDFProgress(name:name)
            self.ui.setBusy(true)
            self.operations.async {
                let result = Result { try bridge.exportPDF(document:document) }
                DispatchQueue.main.async {
                    self.pdfProgress?.orderOut(nil)
                    self.pdfProgress = nil
                    switch result {
                    case .failure(let error):
                        if hasAccess { url.stopAccessingSecurityScopedResource() }
                        self.finishPDF(error:error)
                    case .success(let pdf):
                        let approved = !self.systemQuitRequested && self.confirmPDF(pdf,name:name)
                        self.operations.async {
                            defer { pdf.discard() }
                            let publication = Result { () throws -> Void in
                                guard approved else { return }
                                guard try PowerPointCall.activeDocument(processIdentifier:pid) == document else {
                                    throw HostError("The active presentation changed before publication. Export again from the intended presentation.")
                                }
                                try destination.publish(pdf)
                            }
                            DispatchQueue.main.async {
                                if hasAccess { url.stopAccessingSecurityScopedResource() }
                                do { try publication.get(); self.finishPDF() }
                                catch { self.finishPDF(error:error) }
                            }
                        }
                    }
                }
            }
        }
    }

    private func showPDFProgress(name:String) {
        let panel = NSPanel(contentRect:NSRect(x:0,y:0,width:340,height:58),styleMask:[.titled,.nonactivatingPanel],
                            backing:.buffered,defer:false)
        panel.title = "Export timeline PDF"
        panel.level = .floating
        panel.isReleasedWhenClosed = false
        let spinner = NSProgressIndicator(frame:NSRect(x:14,y:19,width:20,height:20))
        spinner.style = .spinning
        spinner.startAnimation(nil)
        let label = NSTextField(labelWithString:"Exporting " + name + "…")
        label.frame = NSRect(x:45,y:18,width:280,height:21)
        label.lineBreakMode = .byTruncatingMiddle
        panel.contentView?.addSubview(spinner)
        panel.contentView?.addSubview(label)
        panel.center()
        panel.orderFrontRegardless()
        pdfProgress = panel
    }

    private func confirmPDF(_ pdf:StatePDF,name:String) -> Bool {
        guard !pdf.warnings.isEmpty else { return true }
        let alert = NSAlert()
        alert.messageText = "Save the " + String(pdf.pages) + "-page PDF for “" + name + "”?"
        if pdf.warnings.count < 550 && pdf.warnings.split(separator:"\n").count < 9 {
            alert.informativeText = pdf.warnings
        } else {
            alert.informativeText = "Review these pages before saving."
            let scroll = NSScrollView(frame:NSRect(x:0,y:0,width:420,height:155))
            scroll.hasVerticalScroller = true
            scroll.borderType = .bezelBorder
            let text = NSTextView(frame:NSRect(origin:.zero,size:scroll.contentSize))
            text.isEditable = false
            text.isVerticallyResizable = true
            text.textContainer?.widthTracksTextView = true
            text.font = .systemFont(ofSize:NSFont.smallSystemFontSize)
            text.string = pdf.warnings
            scroll.documentView = text
            alert.accessoryView = scroll
        }
        alert.addButton(withTitle:"Save PDF")
        alert.addButton(withTitle:"Cancel")
        alert.alertStyle = .warning
        NSApp.activate(ignoringOtherApps:true)
        return alert.runModal() == .alertFirstButtonReturn
    }

    private func finishPDF(error:Error? = nil) {
        pdfActive = false
        expectedPDFDocument = nil
        ui.setBusy(false)
        if let error, !systemQuitRequested {
            let alert = NSAlert()
            alert.messageText = "The timeline PDF could not be saved."
            alert.informativeText = readable(error)
            alert.addButton(withTitle:"OK")
            NSApp.activate(ignoringOtherApps:true)
            alert.runModal()
        }
        if pdfOnly || systemQuitRequested { pdfOnly = false; close(); return }
        if NSApp.isActive { NSApp.deactivate(); _ = ppt?.activate(options:[]) }
        tick()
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
        if pdfActive {
            if systemQuitRequested { pdfPicker?.cancel(nil) }
            return
        }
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
                    self.nativeEditing = self.current >= 0 && bridge.nativeEdit == .text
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
        deleteTap.stop()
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
        drawingMenuObserver = nil
        drawingCancelTimer?.invalidate()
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
