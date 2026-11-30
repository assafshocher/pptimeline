import AppKit

// The preset numbers below are PowerPoint's native MsoAnimEffect values.
// Entrance and exit use the same preset; the native Effect.Exit flag distinguishes them.
struct AnimationDefaults: Equatable {
    var move = "path"
    var entrance = 1
    var exit = 1

    static var current: AnimationDefaults { load(from:.standard) }

    static func load(from defaults: UserDefaults) -> AnimationDefaults {
        let values = defaults.dictionary(forKey:"StateEditAnimations") ?? [:]
        var result = AnimationDefaults()
        if values["move"] as? String == "teleport" { result.move = "teleport" }
        if let id = values["entrance"] as? Int, TimelinePresets.supportsVisibility(id,exit:false) { result.entrance = id }
        if let id = values["exit"] as? Int, TimelinePresets.supportsVisibility(id,exit:true) { result.exit = id }
        return result
    }

    func save(to defaults: UserDefaults = .standard) {
        defaults.set(["move":move,"entrance":entrance,"exit":exit],forKey:"StateEditAnimations")
    }
}

enum TimelinePresets {
    static func destinationClick(for kind: String, at state: Int) -> Int {
        if kind.hasPrefix("hide") { return state }
        return kind == "entrance" ? max(1, state) : state + 1
    }

    static let visibility = [
        "Appear", "Fly", "Blinds", "Box", "Checkerboard", "Circle", "Crawl", "Diamond",
        "Dissolve", "Fade", "Flash Once", "Peek", "Plus", "Random Bars", "Spiral", "Split",
        "Stretch", "Strips", "Swivel", "Wedge", "Wheel", "Wipe", "Zoom", "Random Effects",
        "Boomerang", "Bounce", "Color Reveal", "Credits", "Ease", "Float", "Grow and Turn",
        "Light Speed", "Pinwheel", "Rise Up", "Swish", "Thin Line", "Unfold", "Whip",
        "Ascend", "Center Revolve", "Faded Swivel", "Descend", "Sling", "Spinner",
        "Stretchy", "Zip", "Arc", "Faded Zoom", "Glide", "Expand", "Flip", "Shimmer", "Fold"
    ]

    static func supportsVisibility(_ id:Int,exit:Bool) -> Bool {
        // Mac PowerPoint accepts Shimmer as an entrance and rejects its Exit flag.
        (1...visibility.count).contains(id) && (!exit || id != 52)
    }

    static func visibilityName(_ id:Int, exit:Bool) -> String {
        if id == 1 { return exit ? "Disappear" : "Appear" }
        if [2,7,12].contains(id) { return visibility[id-1] + (exit ? " Out" : " In") }
        return visibility[id-1]
    }

    static let emphasis = [
        "Change Fill Color", "Change Font", "Change Font Color", "Change Font Size",
        "Change Font Style", "Grow/Shrink", "Change Line Color", "Spin", "Transparency",
        "Bold Flash", "Blast", "Bold Reveal", "Brush on Color", "Brush on Underline",
        "Color Blend", "Color Wave", "Complementary Color", "Complementary Color 2",
        "Contrasting Color", "Darken", "Desaturate", "Flash Bulb", "Flicker",
        "Grow with Color", "Lighten", "Style Emphasis", "Teeter", "Vertical Grow", "Wave"
    ]
    static let paths = [
        "Circle", "Right Triangle", "Diamond", "Hexagon", "Five-Point Star", "Crescent Moon",
        "Square", "Trapezoid", "Heart", "Octagon", "Six-Point Star", "Football", "Equilateral Triangle",
        "Parallelogram", "Pentagon", "Four-Point Star", "Eight-Point Star", "Teardrop",
        "Pointy Star", "Curved Square", "Curved X", "Vertical Figure Eight", "Curvy Star",
        "Loop de Loop", "Buzz Saw", "Horizontal Figure Eight", "Peanut", "Figure Eight Four",
        "Neutron", "Swoosh", "Bean", "Plus", "Inverted Triangle", "Inverted Square", "Left",
        "Turn Right", "Arc Down", "Zigzag", "S-Curve 2", "Sine Wave", "Bounce Left", "Down",
        "Turn Up", "Arc Up", "Heartbeat", "Spiral Right", "Wave", "Curvy Left", "Diagonal Down Right",
        "Turn Down", "Arc Left", "Funnel", "Spring", "Bounce Right", "Spiral Left", "Diagonal Up Right",
        "Turn Up Right", "Arc Right", "S-Curve 1", "Decaying Wave", "Curvy Right", "Stairs Down", "Up", "Right"
    ]
}

private final class PaletteMenuItem: NSMenuItem {
    private let run: () -> Void
    init(_ title:String, run:@escaping () -> Void) {
        self.run = run
        super.init(title:title,action:nil,keyEquivalent:"")
        target = self; action = #selector(trigger)
    }
    required init(coder:NSCoder) { fatalError() }
    @objc private func trigger() { run() }
}

private extension NSMenu {
    @discardableResult
    func command(_ title:String, enabled:Bool = true, checked:Bool = false,
                 _ run:@escaping () -> Void) -> NSMenuItem {
        let entry = PaletteMenuItem(title,run:run)
        entry.isEnabled = enabled
        entry.state = checked ? .on : .off
        addItem(entry)
        return entry
    }
    func section(_ title:String) -> NSMenu {
        let entry = NSMenuItem(title:title,action:nil,keyEquivalent:"")
        let menu = NSMenu(title:title)
        menu.autoenablesItems = false
        entry.submenu = menu; addItem(entry)
        return menu
    }
}

extension TimelineScene {
    // An outline is for navigation while PowerPoint has an active edit or animation pane.
    // Selection of a tile requests a rendered scene from the host before showing its canvas.
    func nativeOutline(lastClick: Int) -> TimelineScene {
        let frames = (0...max(0,lastClick)).map { index in
            TimelineState(index:index,title:index == 0 ? "Start" : "After click \(index)",image:nil,items:[])
        }
        return TimelineScene(token:"",size:size,master:nil,states:frames,background:background,backgroundImage:nil)
    }

    fileprivate var awaitsInitialScan: Bool {
        token.isEmpty && states.first?.title == "View states"
    }
}

// All coordinates received from the engine refer to the top-left of the slide.
// Host window geometry uses AppKit's global screen coordinates.
private final class FloatingPanel: NSPanel {
    // The slide surface may borrow keyboard focus for a direct object selection.
    // The palette and backdrop always leave PowerPoint's keyboard focus alone.
    var takesSelectionKeys = false
    override var canBecomeKey: Bool { takesSelectionKeys }
    override var canBecomeMain: Bool { false }

    init(canvas: Bool) {
        super.init(contentRect: .zero, styleMask: [.borderless, .nonactivatingPanel],
                   backing: .buffered, defer: false)
        isReleasedWhenClosed = false
        isFloatingPanel = true
        level = .floating
        becomesKeyOnlyIfNeeded = true
        hidesOnDeactivate = false
        isExcludedFromWindowsMenu = true
        collectionBehavior = [.canJoinAllSpaces, .fullScreenAuxiliary, .ignoresCycle]
        if #available(macOS 13.0, *) {
            // Keep this companion panel in PowerPoint's Stage Manager set.
            collectionBehavior.insert(.canJoinAllApplications)
        }
        ignoresMouseEvents = canvas
        isOpaque = canvas
        backgroundColor = canvas ? .white : .clear
        hasShadow = !canvas
        animationBehavior = .none
        isMovable = false
        title = canvas ? "PPTimeline state" : "PPTimeline"
    }

    override func constrainFrameRect(_ frameRect: NSRect, to screen: NSScreen?) -> NSRect {
        frameRect
    }
}

private class FlippedView: NSView {
    override var isFlipped: Bool { true }
}

private func drawImage(_ image: NSImage?, in rect: CGRect) {
    image?.draw(in: rect, from: .zero, operation: .sourceOver, fraction: 1,
                respectFlipped: true, hints: [.interpolation: NSImageInterpolation.high.rawValue])
}

private final class PaletteButton: NSButton {
    var run: (() -> Void)?
    init(_ text: String, symbol: String? = nil, help: String, run: @escaping () -> Void) {
        super.init(frame: .zero)
        self.run = run
        title = text
        font = .systemFont(ofSize: 12, weight: .medium)
        cell?.wraps = false
        cell?.usesSingleLineMode = true
        bezelStyle = .rounded
        if let symbol = symbol, let icon = NSImage(systemSymbolName: symbol, accessibilityDescription: nil) {
            image = icon
            imagePosition = .imageOnly
            isBordered = false
        }
        toolTip = help
        setAccessibilityHelp(help)
        if symbol != nil { setAccessibilityLabel(help) }
        target = self
        action = #selector(performAction)
    }
    required init?(coder: NSCoder) { fatalError() }
    @objc private func performAction() { run?() }
}

private final class StateSlider: NSSlider {
    private(set) var isScrubbing = false
    var lastRequested: Int?

    override func mouseDown(with event: NSEvent) {
        isScrubbing = true
        lastRequested = nil
        defer { isScrubbing = false; lastRequested = nil }
        super.mouseDown(with:event)
    }
}

private final class FrameButton: NSButton {
    let frameIndex: Int
    let preview: NSImage?
    let caption: String
    var chosen: Bool = false { didSet { needsDisplay = true } }
    var run: ((Int) -> Void)?

    init(index: Int, title: String, image: NSImage?, run: @escaping (Int) -> Void) {
        frameIndex = index; caption = title; preview = image; self.run = run
        super.init(frame: .zero)
        self.title = ""
        isBordered = false
        target = self
        action = #selector(performAction)
        setAccessibilityLabel(title)
        toolTip = title
    }

    required init?(coder: NSCoder) { fatalError() }
    override var isFlipped: Bool { true }
    @objc private func performAction() { run?(frameIndex) }

    override func draw(_ dirtyRect: NSRect) {
        let box = CGRect(x: 3, y: 3, width: bounds.width - 6, height: bounds.height - 24)
        let paper = NSBezierPath(roundedRect: box, xRadius: 3, yRadius: 3)
        NSColor.controlBackgroundColor.setFill(); paper.fill()
        NSGraphicsContext.saveGraphicsState()
        paper.addClip()
        if let preview = preview, preview.size.width > 0, preview.size.height > 0 {
            let scale = min(box.width / preview.size.width, box.height / preview.size.height)
            let size = CGSize(width: preview.size.width * scale, height: preview.size.height * scale)
            drawImage(preview, in: CGRect(x: box.midX - size.width/2, y: box.midY - size.height/2,
                                          width: size.width, height: size.height))
        } else if let glyph = NSImage(systemSymbolName: "rectangle.stack", accessibilityDescription: nil) {
            drawImage(glyph, in: CGRect(x: box.midX-10, y: box.midY-9, width: 20, height: 18))
        }
        NSGraphicsContext.restoreGraphicsState()
        (chosen ? NSColor.controlAccentColor : NSColor.separatorColor).setStroke()
        paper.lineWidth = chosen ? 2.5 : 1; paper.stroke()
        let style = NSMutableParagraphStyle()
        style.alignment = .center; style.lineBreakMode = .byTruncatingTail
        let textRect = CGRect(x: 0, y: bounds.height-17, width: bounds.width, height: 16)
        (caption as NSString).draw(in: textRect, withAttributes: [
            .font: NSFont.systemFont(ofSize: 11, weight: chosen ? .semibold : .regular),
            .foregroundColor: chosen ? NSColor.labelColor : NSColor.secondaryLabelColor,
            .paragraphStyle: style
        ])
        if window?.firstResponder === self && NSApp.isFullKeyboardAccessEnabled {
            NSColor.keyboardFocusIndicatorColor.setStroke()
            NSBezierPath(roundedRect: bounds.insetBy(dx: 1, dy: 1), xRadius: 5, yRadius: 5).stroke()
        }
    }
}

// One responder belonging to the selected state object. The nonactivating
// panel can receive typing without making the companion the foreground app.
final class StateSelectionResponder: NSTextView {
    var onCommand: ((String,String) -> Void)?
    var onEscape: (() -> Void)?
    private var pendingText: String?
    private var textTimer: Timer?

    func flushText() {
        textTimer?.invalidate()
        textTimer = nil
        guard let text = pendingText else { return }
        pendingText = nil
        onCommand?("type",text)
    }

    private func deleteTextOrObject(_ code:UInt16) {
        if var text = pendingText {
            if code == 51 && !text.isEmpty { text.removeLast() }
            pendingText = text
        } else {
            onCommand?(code == 51 ? "backspace" : "forwardDelete","")
        }
    }

    override func keyDown(with event:NSEvent) {
        let flags = event.modifierFlags.intersection([.command,.option,.control,.shift])
        // A nonactivating panel can receive Command input via keyDown instead
        // of the active application's normal menu-key-equivalent chain.
        if flags.contains(.command), performKeyEquivalent(with:event) { return }
        if flags.isEmpty && (event.keyCode == 51 || event.keyCode == 117) {
            if !event.isARepeat { deleteTextOrObject(event.keyCode) }
            return
        }
        if event.keyCode == 51 || event.keyCode == 117 {
            // A modified text-deletion command cannot remove a whole state object.
            return
        }
        if flags.isEmpty && event.keyCode == 53 { flushText(); onEscape?(); return }
        if flags.isEmpty && [36,76,115,119,123,124,125,126].contains(event.keyCode) {
            let movement = [123:"left",124:"right",125:"down",126:"up"]
            flushText()
            onCommand?(movement[Int(event.keyCode)] ?? "editText","")
            return
        }
        super.keyDown(with:event)
    }

    override func performKeyEquivalent(with event:NSEvent) -> Bool {
        guard event.type == .keyDown, event.keyCode != 54, event.keyCode != 55 else { return false }
        let flags = event.modifierFlags.intersection([.command,.option,.control,.shift])
        let key = event.charactersIgnoringModifiers?.lowercased() ?? ""
        let commands = ["v":"paste","c":"copy","x":"cut","z":"undo","s":"save","a":"selectAll","d":"duplicate"]
        let physical: [UInt16:String] = [9:"paste",8:"copy",7:"cut",6:"undo",1:"save",0:"selectAll",2:"duplicate"]
        let command = commands[key] ?? physical[event.keyCode]
        if flags == [.command,.shift], command == "undo" { flushText(); onCommand?("redo",""); return true }
        if flags == .command, let command { flushText(); onCommand?(command,""); return true }
        if event.keyCode == 51 || event.keyCode == 117 {
            if flags.isEmpty && !event.isARepeat {
                deleteTextOrObject(event.keyCode)
            }
            return true
        }
        if flags.contains(.command), onCommand != nil {
            onCommand?("unsupported","")
            return true
        }
        return super.performKeyEquivalent(with:event)
    }

    override func paste(_ sender:Any?) { onCommand?("paste","") }
    override func copy(_ sender:Any?) { onCommand?("copy","") }
    override func cut(_ sender:Any?) { onCommand?("cut","") }
    override func insertText(_ string:Any, replacementRange:NSRange) {
        let value = (string as? NSAttributedString)?.string ?? (string as? String ?? "")
        guard !value.isEmpty else { return }
        if hasMarkedText() { unmarkText() }
        self.string = ""
        pendingText = (pendingText ?? "") + value
        // Let a fast burst reach Office in one command. This timer is bounded
        // from the first key so a continuous stream cannot delay insertion.
        if textTimer == nil {
            let timer = Timer(timeInterval:0.11,repeats:false) { [weak self] _ in self?.flushText() }
            textTimer = timer
            RunLoop.main.add(timer,forMode:.common)
        }
    }
}

private final class PanelSurface: FlippedView {
    override func draw(_ dirtyRect: NSRect) {
        let edge = NSBezierPath(roundedRect: bounds.insetBy(dx: 0.5, dy: 0.5), xRadius: 10, yRadius: 10)
        NSColor.windowBackgroundColor.setFill(); edge.fill()
        NSColor.separatorColor.setStroke(); edge.lineWidth = 1; edge.stroke()
    }
}

// The state can cover a pan/zoom backdrop as well as the slide itself. During
// text entry, only the actual native text and its caret show through both panels.
private final class StateBackdrop: NSView {
    var aperture: CGRect? { didSet { if oldValue != aperture { needsDisplay = true } } }
    override func draw(_ dirtyRect:NSRect) {
        NSColor.underPageBackgroundColor.setFill()
        dirtyRect.fill()
        if let aperture { aperture.fill(using:.clear) }
    }
}

// Only the native glyph rectangle accepts Office mouse events during typing.
// Ordinary opaque panels behind the painted slide catch clicks elsewhere,
// including a drag which starts outside the text and ends over its caret.
private final class FinishTextView: NSView {
    var onFinish: (() -> Void)?
    private var pressed = false
    override func acceptsFirstMouse(for event:NSEvent?) -> Bool { true }
    override var needsPanelToBecomeKey: Bool { false }
    override func mouseDown(with event:NSEvent) { pressed = true }
    override func mouseDragged(with event:NSEvent) {}
    override func mouseUp(with event:NSEvent) {
        guard pressed else { return }
        pressed = false
        onFinish?()
    }
    override func rightMouseDown(with event:NSEvent) { mouseDown(with:event) }
    override func rightMouseUp(with event:NSEvent) { mouseUp(with:event) }
    override func otherMouseDown(with event:NSEvent) { mouseDown(with:event) }
    override func otherMouseUp(with event:NSEvent) { mouseUp(with:event) }
}

private final class StateCanvas: FlippedView {
    var scene: TimelineScene?
    var shown: TimelineState?
    var onMove: ((Int, TimelineItem, CGPoint) -> Void)?
    var onObjectClick: ((Int, TimelineItem) -> Void)?
    var busy = false
    private(set) var selected: String?
    var onSelection: (() -> Void)?
    var onCanvasDown: ((TimelineItem?,NSEvent) -> Void)?
    var onCanvasUp: (() -> Void)?
    var onContext: ((TimelineItem?,NSEvent,NSView) -> Void)?
    private var canRestoreSource = false
    private var mouseOrigin: CGPoint?
    private var reportClick = false
    private var proposed: CGPoint?
    private var movingArtwork: NSImage?
    var hasPointerGesture: Bool { mouseOrigin != nil }

    var awaitingMove: Bool { !hasPointerGesture && proposed != nil }

    func display(scene: TimelineScene, frame: TimelineState, keepSelection: Bool) {
        let previous = selectedItem
        let next = frame.items.first { $0.key == selected }
        let samePose = next != nil && next?.rect == previous?.rect
        if !keepSelection || !samePose {
            resetMovePreview()
            if !keepSelection || next == nil { selected = nil }
        }
        self.scene = scene; shown = frame
        if let item = selectedItem { prepareSource(for:item) }
        setAccessibilityLabel("Slide at " + frame.title)
        needsDisplay = true
    }

    private func canvasRect(_ r: CGRect) -> CGRect {
        guard let size = scene?.size, size.width > 0, size.height > 0 else { return .zero }
        return CGRect(x: r.minX*bounds.width/size.width, y: r.minY*bounds.height/size.height,
                      width: r.width*bounds.width/size.width, height: r.height*bounds.height/size.height)
    }

    var textAperture: CGRect? { didSet { if oldValue != textAperture { needsDisplay = true } } }
    var placementOutline: CGRect? {
        didSet {
            if let oldValue { setNeedsDisplay(oldValue.insetBy(dx:-3,dy:-3)) }
            if let placementOutline { setNeedsDisplay(placementOutline.insetBy(dx:-3,dy:-3)) }
        }
    }
    private func drawNativeInput() {
        if let textAperture { textAperture.fill(using:.clear) }
        if let outline = placementOutline, outline.width > 1 || outline.height > 1 {
            let path = NSBezierPath(rect:outline)
            NSColor.controlAccentColor.withAlphaComponent(0.12).setFill()
            path.fill()
            NSColor.controlAccentColor.setStroke()
            path.lineWidth = 1.5
            path.stroke()
        }
    }
    var selectedItem: TimelineItem? { shown?.items.first { $0.key == selected } }

    override func draw(_ dirtyRect: NSRect) {
        guard let scene = scene, let shown = shown else { return }
        defer { drawNativeInput() }
        scene.background.setFill(); bounds.fill()
        // Isolated PowerPoint shape exports can differ from the settled slide
        // export (text, effects, clipping). Keep that slide underneath a drag
        // and repaint only the moving object's source and destination.
        let composite = shown.image == nil
        if composite {
            drawImage(scene.backgroundImage, in: bounds)
            for item in shown.items {
                var r = item.rect
                if item.key == selected, let proposed = proposed { r.origin = proposed }
                let area = canvasRect(r)
                if area.intersects(dirtyRect) { drawImage(item.image,in:area) }
            }
        } else {
            drawImage(shown.image, in: bounds)
        }
        if let item = selectedItem {
            var r = item.rect
            if let p = proposed { r.origin = p }
            let box = canvasRect(r).insetBy(dx: -2, dy: -2)
            if proposed != nil && !composite {
                // Restore the vacated footprint from the background and local stack.
                if canRestoreSource {
                    NSGraphicsContext.saveGraphicsState()
                    NSBezierPath(rect:canvasRect(item.rect)).addClip()
                    drawImage(scene.backgroundImage,in:bounds)
                    for other in shown.items where other.key != item.key && other.rect.intersects(item.rect) {
                        drawImage(other.image,in:canvasRect(other.rect))
                    }
                    NSGraphicsContext.restoreGraphicsState()
                }
                // Some effects only export a flattened frame. Move a crop of the
                // visible artwork when an isolated rendering is unavailable.
                if let sprite = movingArtwork ?? item.image {
                    drawImage(sprite, in: canvasRect(r))
                } else if let frame = shown.image {
                    let sx = frame.size.width / scene.size.width, sy = frame.size.height / scene.size.height
                    let source = NSRect(x:item.rect.minX*sx, y:(scene.size.height-item.rect.maxY)*sy,
                                        width:item.rect.width*sx, height:item.rect.height*sy)
                    frame.draw(in:canvasRect(r),from:source,operation:.sourceOver,fraction:1,
                               respectFlipped:true,hints:[.interpolation:NSImageInterpolation.medium.rawValue])
                }
                // Preserve stacking when the moved artwork passes under a shape.
                if let index = shown.items.firstIndex(where:{ $0.key == item.key }) {
                    NSGraphicsContext.saveGraphicsState()
                    NSBezierPath(rect:canvasRect(r)).addClip()
                    for other in shown.items.dropFirst(index+1) where other.rect.intersects(r) {
                        drawImage(other.image,in:canvasRect(other.rect))
                    }
                    NSGraphicsContext.restoreGraphicsState()
                }
            }
            let path = NSBezierPath(roundedRect: box, xRadius: 2, yRadius: 2)
            NSColor.white.withAlphaComponent(0.9).setStroke()
            path.lineWidth = 3; path.stroke()
            NSColor.controlAccentColor.setStroke(); path.lineWidth = 1.5; path.stroke()
            if proposed != nil && !composite && !canRestoreSource {
                let guide = NSBezierPath()
                let start = canvasRect(item.rect)
                guide.move(to: CGPoint(x: start.midX, y: start.midY))
                guide.line(to: CGPoint(x: box.midX, y: box.midY))
                var dash: [CGFloat] = [3, 4]; guide.setLineDash(&dash, count: dash.count, phase: 0)
                NSColor.controlAccentColor.setStroke(); guide.lineWidth = 1; guide.stroke()
            }
        }
    }

    func resetMovePreview() {
        movingArtwork = nil
        mouseOrigin = nil
        proposed = nil
        needsDisplay = true
    }

    func select(_ item:TimelineItem?) {
        guard selected != item?.key else { return }
        selected = item?.key; onSelection?(); needsDisplay = true
    }
    func target(at point:CGPoint) -> TimelineItem? {
        shown?.items.reversed().first { canvasRect($0.rect).contains(point) }
    }
    override func acceptsFirstMouse(for event:NSEvent?) -> Bool { true }
    override var needsPanelToBecomeKey: Bool { false }
    override func mouseDown(with event:NSEvent) {
        onCanvasDown?(target(at:convert(event.locationInWindow,from:nil)),event)
    }
    override func mouseDragged(with event:NSEvent) {
        if let window { continueMove(to:window.convertPoint(toScreen:event.locationInWindow)) }
    }
    override func mouseUp(with event:NSEvent) {
        if let window { finishMove(at:window.convertPoint(toScreen:event.locationInWindow)) }
        onCanvasUp?()
    }
    override func rightMouseDown(with event:NSEvent) {
        let item = busy || awaitingMove ? nil : target(at:convert(event.locationInWindow,from:nil))
        if let item { select(item) }
        onContext?(item,event,self)
    }
    private func prepareSource(for item:TimelineItem) {
        canRestoreSource = scene?.backgroundImage != nil && shown?.items.contains {
            $0.key != item.key && $0.image == nil && $0.rect.intersects(item.rect)
        } == false
    }

    // Match the actual settled pixels in the opaque interior of the moving
    // shape. Use the transparent sprite for edges and translucent fills so the
    // old background does not travel with it. A covering object in the original
    // frame makes sampling ambiguous; in that case use the isolated sprite.
    private func settledArtwork(for item: TimelineItem) -> NSImage? {
        guard let source = item.image, let scene, let shown, let frame = shown.image,
              let rank = shown.items.firstIndex(where:{ $0.key == item.key }),
              !shown.items.dropFirst(rank + 1).contains(where:{ $0.rect.intersects(item.rect) }),
              CGRect(origin:.zero,size:scene.size).contains(item.rect),
              item.rect.width > 0, item.rect.height > 0,
              let slide = frame.cgImage(forProposedRect:nil,context:nil,hints:nil),
              let sprite = source.cgImage(forProposedRect:nil,context:nil,hints:nil) else { return nil }
        let sx = CGFloat(slide.width) / scene.size.width, sy = CGFloat(slide.height) / scene.size.height
        let pixelRect = CGRect(x:item.rect.minX*sx,y:item.rect.minY*sy,width:item.rect.width*sx,height:item.rect.height*sy)
        let width = max(1,Int(pixelRect.width.rounded())), height = max(1,Int(pixelRect.height.rounded()))
        guard width <= 2048, height <= 2048,
              let opacity = CGContext(data:nil,width:width,height:height,bitsPerComponent:8,bytesPerRow:0,
                                      space:CGColorSpaceCreateDeviceGray(),bitmapInfo:CGImageAlphaInfo.none.rawValue),
              let data = opacity.data,
              let output = CGContext(data:nil,width:width,height:height,bitsPerComponent:8,bytesPerRow:0,
                                     space:CGColorSpace(name:CGColorSpace.sRGB)!,bitmapInfo:CGBitmapInfo.byteOrder32Big.rawValue | CGImageAlphaInfo.premultipliedLast.rawValue),
              let sourceData = output.data
        else { return nil }
        let bounds = CGRect(x:0,y:0,width:width,height:height)
        output.draw(sprite,in:bounds)
        let alpha = data.assumingMemoryBound(to:UInt8.self)
        let rgba = sourceData.assumingMemoryBound(to:UInt8.self)
        for y in 0..<height {
            let row = alpha.advanced(by:y*opacity.bytesPerRow)
            let pixels = rgba.advanced(by:y*output.bytesPerRow)
            for x in 0..<width { row[x] = pixels[4*x+3] == 255 ? 255 : 0 }
        }
        guard let mask = opacity.makeImage() else { return nil }
        output.clip(to:bounds,mask:mask)
        // Map the original subpixel shape rectangle exactly to our raster,
        // keeping PowerPoint's top-down slide coordinates and Core Graphics' Y-up space.
        let scaleX = bounds.width / pixelRect.width, scaleY = bounds.height / pixelRect.height
        let slideRect = CGRect(x:-pixelRect.minX*scaleX,y:(pixelRect.maxY-CGFloat(slide.height))*scaleY,
                               width:CGFloat(slide.width)*scaleX,height:CGFloat(slide.height)*scaleY)
        output.draw(slide,in:slideRect)
        return output.makeImage().map { NSImage(cgImage:$0,size:item.rect.size) }
    }

    func beginMove(_ item: TimelineItem, at screenPoint: CGPoint) {
        guard !busy, !awaitingMove else { return }
        reportClick = true
        select(item)
        prepareSource(for:item)
        mouseOrigin = screenPoint
        proposed = nil
        movingArtwork = nil
        needsDisplay = true
    }

    func continueMove(to point: CGPoint) {
        guard let start = mouseOrigin, let item = selectedItem, let size = scene?.size,
              bounds.width > 0, bounds.height > 0 else { return }
        let dx = point.x-start.x, dy = start.y-point.y
        guard proposed != nil || hypot(dx,dy) >= 2 else { return }
        reportClick = false
        guard item.movable else { return }
        let origin = CGPoint(x:item.rect.minX+dx*size.width/bounds.width,
                             y:item.rect.minY+dy*size.height/bounds.height)
        if origin == proposed { return }
        if proposed == nil { movingArtwork = settledArtwork(for:item) }
        let from = canvasRect(item.rect)
        let last = canvasRect(CGRect(origin:proposed ?? item.rect.origin,size:item.rect.size))
        let next = canvasRect(CGRect(origin:origin,size:item.rect.size))
        proposed = origin
        setNeedsDisplay(from.union(last).union(next).insetBy(dx:-6,dy:-6))
        displayIfNeeded()
    }

    func finishMove(at point: CGPoint) {
        guard hasPointerGesture else { return }
        continueMove(to:point)
        mouseOrigin = nil
        if let target = proposed, let item = selectedItem, let index = shown?.index {
            guard hypot(target.x-item.rect.minX,target.y-item.rect.minY) > 0.01 else { resetMovePreview(); return }
            if let onMove { onMove(index,item,target) } else { resetMovePreview() }
        } else if reportClick, !busy, let item = selectedItem, let index = shown?.index {
            onObjectClick?(index,item)
        }
        reportClick = false
    }
}

enum DrawingInputSurface { case editor, picker, other }

final class TimelineUI: NSObject {
    var onDrawingSurface: ((CGPoint) -> DrawingInputSurface)?
    var onDrawingArmChanged: ((Bool) -> Void)?
    var onMove: ((Int, TimelineItem, CGPoint) -> Void)?
    var onObjectClick: ((Int, TimelineItem) -> Void)?
    var onClearSelection: ((Int) -> Void)?
    var onHide: ((Int,TimelineItem,String) -> Void)?
    var onKeyboardDeleteInvalidated: (() -> Void)?
    var onNativeObjectSelection: ((Int,TimelineItem) -> Void)?
    var onSelectionCommand: ((Int,TimelineItem,String,String) -> Void)?
    var onAddAnimation: ((Int,TimelineItem,String,Int) -> Void)?
    var onDefaultsChanged: ((AnimationDefaults) -> Void)?
    var onState: ((Int) -> Void)?
    var onClose: (() -> Void)?
    var onAppend: (() -> Void)?

    private enum Pick { case animate, hide }
    private var pick: Pick?
    private var directDeleteKey: String?
    private var movedDeleteKey: String?
    private var deleteScope: NSMenu?
    #if TIMELINE_TESTS
    var presentDeleteScopeForTesting: ((NSMenu) -> Void)?
    #endif
    private var outsideMonitor: Any?
    private var toolsButton: NSButton?
    private enum SizeMode { case filmstrip, compact, badge }
    private var mode = SizeMode.filmstrip
    private var scene: TimelineScene?
    private var state = -1
    private var busy = false
    private var lastWindow = NSRect.zero
    private var lastSlide = NSRect.zero
    private var message: String?
    private var editingNatively = false
    private var nativeDrawingToolActive = false
    private var explicitDrawing = false
    private(set) var drawingPickerSuspended = false
    var canSuspendForDrawingPicker: Bool { explicitDrawing && nativeDrawingToolActive && !placingOnNativeSlide }
    var canKeepStateBehindPicker: Bool {
        isShowing && state >= 0 && !busy && !editingNatively && !canvas.hasPointerGesture && !canvas.awaitingMove &&
            (!nativeDrawingToolActive || canSuspendForDrawingPicker)
    }
    func suspendForDrawingPicker() {
        guard canKeepStateBehindPicker else { return }
        // The menu owns its input. Keep a shield over the slide until the host
        // has identified the original document window and numbered state again.
        drawingPickerSuspended = true
        canvasWindow.ignoresMouseEvents = false
        bar.orderOut(nil)
    }
    func resumeDrawingAfterPicker() {
        guard drawingPickerSuspended && canKeepStateBehindPicker else { return }
        drawingPickerSuspended = false
        if isShowing { updateWindows() }
    }
    private var placementStart: CGPoint?
    private var placementExpiry: Timer?
    private var caretBounds: CGRect?
    private var nativePaperFrame: CGRect?
    private let stateBackdrop = StateBackdrop(frame:.zero)
    private var textGuards: [FloatingPanel] = []
    private var placingOnNativeSlide = false
    private var placementMonitor: Any?
    private var releaseTimer: Timer?
    private var releasedAt: TimeInterval?
    private var observedButtonDown = false
    private var placementActivationObserver: NSObjectProtocol?
    var hasStateDrag: Bool { canvas.hasPointerGesture }
    var awaitingNativePlacement: Bool { nativeDrawingToolActive || placingOnNativeSlide }
    func resolveStateDrag() {
        if !placingOnNativeSlide { stopWatchingRelease() }
        canvas.resetMovePreview()
        updateActions()
    }
    private var timelineNotice: String?
    private var noticeField: NSTextField?
    private var noticeTimer: Timer?
    private let defaultsStore: UserDefaults
    private var preferences: AnimationDefaults { .load(from:defaultsStore) }
    private let bar = FloatingPanel(canvas: false)
    private let canvasWindow = FloatingPanel(canvas: true)
    private let backdrop = FloatingPanel(canvas: true)
    private var backdropFrame: NSRect?
    private let surface = PanelSurface(frame:.zero)
    private let canvas = StateCanvas(frame:.zero)
    private let selectionResponder = StateSelectionResponder(frame:.zero)
    private var finishingKeySelection = false
    private var slider: StateSlider?
    private var stateLabel: NSButton?
    private var progress: NSProgressIndicator?
    private var addStateButton: NSButton?
    private var tiles: [FrameButton] = []
    private var filmScroll: NSScrollView?
    private var filmContent: NSView?
    private var isShowing = false

    init(defaults: UserDefaults = .standard) {
        defaultsStore = defaults
        super.init()
        canvasWindow.isOpaque = false
        canvasWindow.backgroundColor = .clear
        backdrop.isOpaque = false
        backdrop.backgroundColor = .clear
        backdrop.contentView = stateBackdrop
        backdrop.setAccessibilityElement(false)
        bar.contentView = surface
        canvasWindow.contentView = canvas
        selectionResponder.drawsBackground = false
        selectionResponder.isRichText = false
        selectionResponder.isAutomaticQuoteSubstitutionEnabled = false
        selectionResponder.isAutomaticDashSubstitutionEnabled = false
        selectionResponder.setAccessibilityElement(false)
        canvas.addSubview(selectionResponder)
        selectionResponder.onEscape = { [weak self] in self?.invalidateKeyboardDeleteSelection() }
        selectionResponder.onCommand = { [weak self] command,value in
            guard let self, self.canvasWindow.isKeyWindow, let item=self.keyboardSelectionTarget else { return }
            self.onSelectionCommand?(self.state,item,command,value)
        }
        canvas.setAccessibilityElement(true)
        canvas.setAccessibilityRole(.group)
        canvas.setAccessibilityHelp("Drag a visible object to move it at this state.")
        canvas.onSelection = { [weak self] in
            guard let self else { return }
            self.updateActions()
        }
        canvas.onCanvasDown = { [weak self] item,event in self?.pickItem(item,event:event) }
        canvas.onCanvasUp = { [weak self] in self?.stopWatchingRelease(); self?.endPick() }
        canvas.onContext = { [weak self] item,event,view in
            guard let self, !self.drawingPickerSuspended, !self.editingNatively else { return }
            if item?.key != self.directDeleteKey {
                self.invalidateKeyboardDeleteSelection()
                self.onClearSelection?(self.state)
            }
            self.endPick()
            guard let item else { return }
            NSMenu.popUpContextMenu(self.actionsMenu(for:item),with:event,for:view)
        }
        canvas.onObjectClick = { [weak self] i,item in
            guard let self else { return }
            self.directDeleteKey = i >= 0 && item.movable ? item.key : nil
            self.onObjectClick?(i,item)
        }
        canvas.onMove = { [weak self] i, item, p in
            guard let self else { return }
            self.movedDeleteKey = i > 0 && item.movable ? item.key : nil
            if let onMove = self.onMove { onMove(i,item,p) } else { self.resolveStateDrag() }
        }
    }

    func present(scene newScene: TimelineScene, state requested: Int, slideFrame: NSRect, windowFrame: NSRect) {
        display(scene:newScene,state:requested,slideFrame:slideFrame,windowFrame:windowFrame,native:false)
    }

    func presentNative(scene: TimelineScene, state: Int, windowFrame: NSRect) {
        display(scene:scene,state:state,slideFrame:lastSlide,windowFrame:windowFrame,native:true)
    }

    private func display(scene newScene: TimelineScene, state requested: Int, slideFrame: NSRect,
                         windowFrame: NSRect, native: Bool) {
        let s = requested == -1 || newScene.states.contains(where: { $0.index == requested }) ? requested : -1
        let oldScene = scene, same = oldScene?.token == newScene.token && state == s
        if oldScene?.token != newScene.token { clearNotice() }
        let oldImage = oldScene?.states.first(where: { $0.index == s })?.image
        let newImage = newScene.states.first(where: { $0.index == s })?.image
        let sameFrame = same && oldImage != nil && oldImage === newImage
        let sameStrip = mode == .compact && slider != nil && message == nil && !newScene.awaitsInitialScan
            && lastWindow.width == windowFrame.width
        // Scrubbing a loaded slide should update the two highlighted thumbnails.
        // Rebuilding the whole strip here gets expensive on long timelines.
        let reuseFilm = mode == .filmstrip && isShowing && !tiles.isEmpty && message == nil &&
            lastWindow.width == windowFrame.width && oldScene?.token == newScene.token &&
            oldScene?.states.count == newScene.states.count && oldScene?.master === newScene.master &&
            oldScene?.states.first?.image === newScene.states.first?.image &&
            oldScene?.awaitsInitialScan == newScene.awaitsInitialScan &&
            ((state >= 0 && !editingNatively) == (s >= 0 && !native)) && (state > 0) == (s > 0)
        let stateChanged = s != state
        let retainFilmPosition = native && isShowing && state == s && oldScene?.awaitsInitialScan == false
        let sameSlide = oldScene?.token.components(separatedBy:"-").first == newScene.token.components(separatedBy:"-").first
        if !same || native { revokeDeleteSelection(keepPendingMove:sameSlide && !stateChanged && !native) }
        scene = newScene; state = s; isShowing = true; message = nil
        if !sameSlide || stateChanged || native { setNativeDrawingToolActive(false); resolveStateDrag() }
        else if lastSlide != slideFrame, canvas.hasPointerGesture { resolveStateDrag() }
        if pick != nil && (!sameSlide || stateChanged || native) { endPick() }
        editingNatively = native
        // A live outline may carry click labels only. Keep the last painted
        // slide underneath the native caret until a rendered state arrives.
        if !sameFrame, let frame = newScene.states.first(where: { $0.index == s }),
           !native || frame.image != nil || !frame.items.isEmpty {
            clearPlacementOutline()
            canvas.display(scene: newScene, frame: frame, keepSelection: sameSlide && !stateChanged && !native)
        }
        lastWindow = windowFrame; lastSlide = slideFrame
        if sameStrip {
            updateCompactLabels()
            updateNotice()
        } else if reuseFilm {
            if stateChanged {
                for tile in tiles where tile.chosen != (tile.frameIndex == s) { tile.chosen = tile.frameIndex == s }
                if let tile = tiles.first(where:{ $0.chosen && $0.frameIndex >= 0 }) { filmContent?.scrollToVisible(tile.frame) }
            }
            updateActions()
            updateNotice()
        } else { layoutBar(retainFilmPosition:retainFilmPosition) }
        updateWindows()
    }

    func setCaretBounds(_ rect:CGRect?) {
        guard caretBounds != rect else { return }
        caretBounds = rect
        updateTextAperture()
    }

    func setNativePaperFrame(_ frame:CGRect) {
        guard nativePaperFrame != frame else { return }
        nativePaperFrame = frame
        updateTextAperture()
    }

    private func updateTextAperture() {
        var aperture: CGRect?
        if editingNatively, let rect = caretBounds, let size = canvas.scene?.size,
           size.width > 0, size.height > 0 {
            let paper = nativePaperFrame ?? lastSlide
            aperture = CGRect(x:paper.minX+rect.minX*paper.width/size.width,
                              y:paper.maxY-rect.maxY*paper.height/size.height,
                              width:rect.width*paper.width/size.width,
                              height:rect.height*paper.height/size.height).insetBy(dx:-3,dy:-3).integral
        }
        canvas.textAperture = aperture.map { canvas.convert(canvasWindow.convertFromScreen($0),from:nil) }
        stateBackdrop.aperture = aperture.map { stateBackdrop.convert(backdrop.convertFromScreen($0),from:nil) }
        updateTextGuards(aperture:aperture)
    }

    private func updateTextGuards(aperture:CGRect?) {
        guard isShowing, editingNatively, canvasWindow.isVisible else {
            for panel in textGuards where panel.isVisible { panel.orderOut(nil) }
            return
        }
        let area = backdrop.isVisible ? backdrop.frame.union(canvasWindow.frame) : canvasWindow.frame
        let hole = aperture?.intersection(area) ?? .null
        var frames: [CGRect] = []
        if hole.isNull || hole.isEmpty {
            frames = [area]
        } else {
            frames = [
                CGRect(x:area.minX,y:area.minY,width:area.width,height:hole.minY-area.minY),
                CGRect(x:area.minX,y:hole.maxY,width:area.width,height:area.maxY-hole.maxY),
                CGRect(x:area.minX,y:hole.minY,width:hole.minX-area.minX,height:hole.height),
                CGRect(x:hole.maxX,y:hole.minY,width:area.maxX-hole.maxX,height:hole.height)
            ].filter { !$0.isEmpty }
        }
        while textGuards.count < frames.count {
            let panel = FloatingPanel(canvas:true)
            panel.title = "PPTimeline finish text"
            panel.ignoresMouseEvents = false
            let guardView = FinishTextView(frame:.zero)
            guardView.setAccessibilityElement(false)
            guardView.onFinish = { [weak self] in
                guard let self, self.isShowing, self.editingNatively, !self.busy, self.state >= 0 else { return }
                self.onState?(self.state)
            }
            panel.contentView = guardView
            textGuards.append(panel)
        }
        let below = backdrop.isVisible ? backdrop.windowNumber : canvasWindow.windowNumber
        for (index,panel) in textGuards.enumerated() {
            guard index < frames.count else { panel.orderOut(nil); continue }
            if panel.frame != frames[index] { panel.setFrame(frames[index],display:false) }
            panel.order(.below,relativeTo:below)
        }
    }

    func setBackdropFrame(_ frame: NSRect?) {
        guard backdropFrame != frame else { return }
        backdropFrame = frame
        if isShowing { updateWindows() }
    }

    func setGeometry(slideFrame: NSRect, windowFrame: NSRect) {
        guard lastWindow != windowFrame || lastSlide != slideFrame else { return }
        let oldWidth = lastWindow.width
        if lastSlide != slideFrame, canvas.hasPointerGesture { resolveStateDrag() }
        lastWindow = windowFrame; lastSlide = slideFrame
        guard isShowing else { return }
        if oldWidth != windowFrame.width { layoutBar() }
        updateWindows()
    }

    func hide() {
        isShowing = false
        drawingPickerSuspended = false
        invalidateKeyboardDeleteSelection()
        endPick()
        hidePreview(); bar.orderOut(nil)
    }

    func setBusy(_ busy: Bool) {
        self.busy = busy; canvas.busy = busy
        if busy {
            revokeDeleteSelection(keepPendingMove:canvas.awaitingMove)
            endPick(); setNativeDrawingToolActive(false)
            if canvas.hasPointerGesture { resolveStateDrag() }
        }
        refreshBusy()
        if !busy { canvas.needsDisplay = true }
    }

    func showMessage(_ text: String, windowFrame: NSRect) {
        invalidateKeyboardDeleteSelection()
        endPick()
        clearNotice()
        scene = nil; state = -1
        editingNatively = false
        lastWindow = windowFrame; isShowing = true; message = text
        layoutBar(); updateWindows()
    }

    func showNativeEditing() {
        guard isShowing, state >= 0, !editingNatively else { return }
        invalidateKeyboardDeleteSelection()
        endPick()
        editingNatively = true
        canvas.select(nil)
        clearPlacementOutline()
        layoutBar(retainFilmPosition:true)
        updateWindows()
    }

    private func hidePreview() {
        clearPlacementOutline()
        canvas.textAperture = nil
        stateBackdrop.aperture = nil
        for panel in textGuards where panel.isVisible { panel.orderOut(nil) }
        setNativeDrawingToolActive(false)
        resolveStateDrag()
        canvasWindow.ignoresMouseEvents = true
        canvasWindow.orderOut(nil); backdrop.orderOut(nil)
    }

    func showNotice(_ notice: String) {
        guard isShowing, scene != nil, message == nil, !notice.isEmpty else { return }
        clearNotice()
        timelineNotice = notice
        layoutBar(); updateWindows()
        noticeTimer = Timer.scheduledTimer(withTimeInterval:12,repeats:false) { [weak self] _ in
            guard let self = self else { return }
            self.clearNotice()
            if self.isShowing { self.layoutBar(); self.updateWindows() }
        }
    }

    private func clearNotice() {
        noticeTimer?.invalidate(); noticeTimer = nil; timelineNotice = nil
    }

    private func choose(_ target: Int) {
        guard let sc = scene, target == -1 || sc.states.contains(where: { $0.index == target }) else { return }
        invalidateKeyboardDeleteSelection()
        // The host commits the old state's pending additions and arms the new state
        // before presenting it. Keep its last confirmed selection during that transition.
        onState?(target)
    }

    private func closeRequested() {
        hide(); onClose?()
    }

    private func sized(_ m: SizeMode) {
        endPick()
        mode = m; layoutBar(); updateWindows()
    }

    private func titleForState() -> String {
        if nativeDrawingToolActive { return "Draw" }
        let last = scene?.states.last?.index ?? 0
        if last == 0 { return state < 0 ? "Master" : "Start" }
        return state < 0 ? "M / \(last)" : "\(state) / \(last)"
    }

    private func refreshBusy() {
        if busy { progress?.startAnimation(nil) } else { progress?.stopAnimation(nil) }
        addStateButton?.isEnabled = !busy && onAppend != nil
        slider?.isEnabled = (scene?.states.last?.index ?? 0) > 0
        stateLabel?.title = titleForState()
        updateActions()
    }

    private func updateCompactLabels() {
        stateLabel?.title = titleForState()
        guard let slider else { return }
        let last = scene?.states.last?.index ?? 0
        let maxValue = Double(max(1,last)), ticks = last < 16 ? last+1 : 0
        if slider.maxValue != maxValue { slider.maxValue = maxValue }
        if slider.numberOfTickMarks != ticks {
            slider.numberOfTickMarks = ticks
            slider.allowsTickMarkValuesOnly = ticks > 1
        }
        slider.isEnabled = last > 0
        if !slider.isScrubbing { slider.doubleValue = Double(max(0,state)) }
        slider.setAccessibilityValueDescription(state < 0 ? "Master, \(last) clicks" : "After \(state) of \(last) clicks")
    }

    private var canTarget: Bool {
        state >= 0 && !busy && !editingNatively && canvas.shown?.items.contains(where:{ $0.movable }) == true
    }

    private var canSelectObject: Bool {
        isShowing && canTarget && canvasWindow.isVisible && !awaitingNativePlacement &&
            !canvas.hasPointerGesture && !canvas.awaitingMove && pick == nil
    }

    private var canDeleteSelection: Bool { state > 0 && canSelectObject && onHide != nil }

    var keyboardDeleteTarget: TimelineItem? { canDeleteSelection ? keyboardSelectionTarget : nil }

    // Only a direct state-canvas selection may lend its native shape to the ribbon.
    var keyboardSelectionTarget: TimelineItem? {
        guard canSelectObject, deleteScope == nil, let item = canvas.selectedItem,
              item.key == directDeleteKey, item.movable else { return nil }
        return item
    }

    func takeSelectionKeys() -> Bool {
        guard keyboardSelectionTarget != nil, canvasWindow.isVisible else { return false }
        canvasWindow.takesSelectionKeys = true
        canvasWindow.makeKey()
        guard canvasWindow.makeFirstResponder(selectionResponder), canvasWindow.isKeyWindow else {
            releaseSelectionKeys(); return false
        }
        return true
    }

    func releaseSelectionKeys() {
        guard canvasWindow.takesSelectionKeys, !finishingKeySelection else { return }
        finishingKeySelection = true
        selectionResponder.flushText()
        canvasWindow.takesSelectionKeys = false
        if canvasWindow.firstResponder === selectionResponder { canvasWindow.makeFirstResponder(nil) }
        if canvasWindow.isKeyWindow { canvasWindow.resignKey() }
        finishingKeySelection = false
    }

    var ownsSelectionKeys: Bool {
        canvasWindow.isKeyWindow && canvasWindow.firstResponder === selectionResponder
    }

    func flushSelectionText() { selectionResponder.flushText() }

    func invalidateKeyboardDeleteSelection() { revokeDeleteSelection(keepPendingMove:false) }

    private func revokeDeleteSelection(keepPendingMove:Bool) {
        releaseSelectionKeys()
        if !keepPendingMove { movedDeleteKey = nil }
        let oldMenu = deleteScope
        deleteScope = nil
        oldMenu?.cancelTrackingWithoutAnimation()
        let wasAuthorized = directDeleteKey != nil
        directDeleteKey = nil
        if wasAuthorized { onKeyboardDeleteInvalidated?() }
    }

    func confirmMovedDeleteTarget(state:Int,key:String) {
        defer { movedDeleteKey = nil }
        guard self.state == state, canDeleteSelection, key == movedDeleteKey,
              let item = canvas.selectedItem, item.movable, key == item.key else { return }
        directDeleteKey = key
    }

    func requestKeyboardDelete(state:Int,item:TimelineItem) {
        guard self.state == state, let target=keyboardDeleteTarget, target.key == item.key else { return }
        requestDelete(target)
    }

    private func requestDelete(_ item:TimelineItem) {
        guard canDeleteSelection, deleteScope == nil, canvas.selected == item.key,
              item.movable, let scene else { return }
        let click = state
        let visibleLater = scene.states.contains { frame in
            frame.index > click && frame.items.contains { later in
                later.key == item.key || (item.logicalKey != nil && later.logicalKey == item.logicalKey)
            }
        }
        guard visibleLater else { onHide?(click,item,"hide-state"); return }

        let menu = NSMenu(title:"Delete scope")
        menu.autoenablesItems = false
        menu.command("Remove " + item.name + " at click " + String(click) + "?",enabled:false) {}
        let chooseScope: (String) -> Void = { [weak self, weak menu] kind in
            guard let self, let menu, self.deleteScope === menu, self.canDeleteSelection,
                  self.canvas.selected == item.key, self.targetStillExists(item,at:click,token:scene.token) else { return }
            self.deleteScope = nil
            self.onHide?(click,item,kind)
        }
        let preferred = menu.command("Only this state") { chooseScope("hide-state") }
        preferred.keyEquivalent = "\r"
        preferred.keyEquivalentModifierMask = []
        menu.command("This and following states") { chooseScope("hide-following") }
        menu.addItem(.separator())
        menu.command("Cancel") {}
        deleteScope = menu
        defer { if deleteScope === menu { deleteScope = nil } }
        #if TIMELINE_TESTS
        if let presentDeleteScopeForTesting { presentDeleteScopeForTesting(menu); return }
        #endif
        let x = item.rect.midX * canvas.bounds.width / scene.size.width
        let y = item.rect.maxY * canvas.bounds.height / scene.size.height + 5
        menu.popUp(positioning:nil,at:NSPoint(x:max(0,min(x,canvas.bounds.width)),
                                             y:max(0,min(y,canvas.bounds.height))),in:canvas)
    }

    private var gestureHint: String? {
        guard mode == .filmstrip, state >= 0, !editingNatively else { return nil }
        switch pick {
        case .animate: return "Click the object you want to animate."
        case .hide: return "Click the object to remove at this click."
        case nil:
            if nativeDrawingToolActive { return "Choose Insert → Shapes or Text Box. Esc cancels." }
            if let item = canvas.selectedItem, !item.movable {
                return item.name + " is view-only here. Choose Master to edit it."
            }
            return nil
        }
    }

    private func updateActions() {
        guard isShowing, mode == .filmstrip, state >= 0, !editingNatively, message == nil else { return }
        let oldSize = surface.frame.size
        updateNotice()
        if surface.frame.size != oldSize { updateWindows() }
    }

    private func endPick() {
        if let outsideMonitor { NSEvent.removeMonitor(outsideMonitor); self.outsideMonitor = nil }
        guard pick != nil else { return }
        pick = nil
        updateActions()
    }

    private func stopWatchingRelease() {
        releaseTimer?.invalidate(); releaseTimer = nil; releasedAt = nil; observedButtonDown = false
    }

    private func watchRelease() {
        stopWatchingRelease()
        observedButtonDown = NSEvent.pressedMouseButtons & 1 != 0
        let timer = Timer(timeInterval:0.12,repeats:true) { [weak self] timer in
            guard let self else { timer.invalidate(); return }
            self.observeGestureButton(NSEvent.pressedMouseButtons & 1 != 0,at:ProcessInfo.processInfo.systemUptime)
        }
        releaseTimer = timer
        RunLoop.main.add(timer,forMode:.common)
    }

    // Mouse-up can be delivered to a different window. Allow a normal queued
    // mouse-up to finish first, then discard a stranded gesture without writing it.
    func observeGestureButton(_ down:Bool, at time:TimeInterval) {
        guard placingOnNativeSlide || canvas.hasPointerGesture else { stopWatchingRelease(); return }
        if down { observedButtonDown = true; releasedAt = nil; return }
        // Local accessibility input can deliver a complete gesture without
        // changing hardware state. A press must have been sampled before its loss.
        guard observedButtonDown else { return }
        guard let releasedAt else { self.releasedAt = time; return }
        guard time - releasedAt >= 0.24 else { return }
        if placingOnNativeSlide { setNativeDrawingToolActive(false) }
        else { resolveStateDrag() }
    }

    // Native shape placement needs its own first mouse-down. Release exactly
    // one slide gesture and reclaim the canvas on mouse-up, even after a drag
    // out of the slide. Keyboard paste already goes directly to PowerPoint.
    func setNativeDrawingToolActive(_ active: Bool, confirmed: Bool = false) {
        if active {
            guard isShowing, state >= 0, !busy, !editingNatively, !canvas.hasPointerGesture,
                  !canvas.awaitingMove else { return }
            invalidateKeyboardDeleteSelection()
        }
        if active && confirmed && nativeDrawingToolActive {
            // A committed menu choice may arrive after the explicit Draw click.
            // Preserve its original marker baseline and consume this gesture once.
            return
        }
        guard nativeDrawingToolActive != active else { return }
        let wasSuspended = drawingPickerSuspended
        nativeDrawingToolActive = active
        explicitDrawing = active && !confirmed
        drawingPickerSuspended = false
        onDrawingArmChanged?(active)
        let restoreAfterPlacement = placingOnNativeSlide
        if restoreAfterPlacement { stopWatchingRelease() }
        placingOnNativeSlide = false
        clearPlacementOutline()
        if let placementMonitor { NSEvent.removeMonitor(placementMonitor); self.placementMonitor = nil }
        if let observer = placementActivationObserver {
            NSWorkspace.shared.notificationCenter.removeObserver(observer)
            placementActivationObserver = nil
        }
        canvasWindow.ignoresMouseEvents = active
        if active {
            endPick()
            placementMonitor = NSEvent.addGlobalMonitorForEvents(matching:[.leftMouseDown,.leftMouseDragged,.leftMouseUp,.keyDown,.rightMouseDown,.otherMouseDown]) { [weak self] event in
                guard let self else { return }
                switch event.type {
                case .leftMouseDown, .leftMouseDragged:
                    let point:CGPoint
                    if let location = event.cgEvent?.location, let display = NSScreen.screens.first {
                        point = CGPoint(x:location.x,y:display.frame.maxY-location.y)
                    } else { point = NSEvent.mouseLocation }
                    if event.type == .leftMouseDown { self.nativePlacementMouseDown(at:point,confirmed:confirmed) }
                    else { self.nativePlacementMoved(to:point) }
                case .leftMouseUp:
                    if self.placingOnNativeSlide {
                        let outline = self.canvas.placementOutline
                        self.setNativeDrawingToolActive(false)
                        // Office may materialize the new shape just after mouse-up.
                        // Hold its footprint until the first rendered result arrives.
                        self.canvas.placementOutline = outline
                        self.placementExpiry = Timer.scheduledTimer(withTimeInterval:1.5,repeats:false) { [weak self] _ in
                            self?.clearPlacementOutline()
                        }
                    }
                case .keyDown:
                    if event.keyCode == 53 || (!self.placingOnNativeSlide && !self.drawingPickerSuspended) { self.setNativeDrawingToolActive(false) }
                default:
                    self.setNativeDrawingToolActive(false)
                }
            }
            placementActivationObserver = NSWorkspace.shared.notificationCenter.addObserver(
                forName:NSWorkspace.didActivateApplicationNotification,object:nil,queue:.main
            ) { [weak self] note in
                guard let app = note.userInfo?[NSWorkspace.applicationUserInfoKey] as? NSRunningApplication,
                      app.bundleIdentifier?.lowercased() != "com.microsoft.powerpoint" else { return }
                self?.setNativeDrawingToolActive(false)
            }
        }
        updateActions()
        stateLabel?.title = titleForState()
        stateLabel?.toolTip = active ? "Cancel PowerPoint placement" : "Show selected state preview"
        if (restoreAfterPlacement || wasSuspended) && isShowing { updateWindows() }
    }

    func nativePlacementMouseDown(at point:CGPoint,confirmed:Bool) {
        guard nativeDrawingToolActive else { return }
        switch onDrawingSurface?(point) ?? .editor {
        case .picker:
            if canSuspendForDrawingPicker { suspendForDrawingPicker() }
            else { setNativeDrawingToolActive(false) }
            return
        case .other:
            setNativeDrawingToolActive(false); return
        case .editor: break
        }
        if drawingPickerSuspended { return }
        if lastSlide.contains(point) {
            clearPlacementOutline()
            placementStart = canvas.convert(canvasWindow.convertPoint(fromScreen:point),from:nil)
            placingOnNativeSlide = true
            watchRelease()
        } else if confirmed || !lastWindow.contains(point) {
            setNativeDrawingToolActive(false)
        }
    }

    func nativePlacementMoved(to screenPoint:CGPoint) {
        guard placingOnNativeSlide, let start = placementStart else { return }
        let end = canvas.convert(canvasWindow.convertPoint(fromScreen:screenPoint),from:nil)
        canvas.placementOutline = CGRect(x:min(start.x,end.x),y:min(start.y,end.y),
                                         width:abs(end.x-start.x),height:abs(end.y-start.y))
        canvas.displayIfNeeded()
    }

    private func clearPlacementOutline() {
        placementStart = nil
        placementExpiry?.invalidate()
        placementExpiry = nil
        canvas.placementOutline = nil
    }

    private func beginPick(_ action: Pick, from sender:NSView) {
        guard canTarget, action != .hide || state > 0 else { return }
        setNativeDrawingToolActive(false)
        if pick == action { endPick(); return }
        endPick()
        if let item = canvas.selectedItem, item.movable {
            if action == .animate {
                showPresets(for:item,from:sender)
                return
            }
            if action == .hide {
                requestDelete(item)
                return
            }
        }
        pick = action
        updateActions()
        // Selecting a native ribbon control cancels the pending target picker.
        outsideMonitor = NSEvent.addGlobalMonitorForEvents(matching:[.leftMouseDown,.rightMouseDown,.otherMouseDown]) { [weak self] _ in
            self?.endPick()
        }
    }

    private func pickItem(_ item:TimelineItem?,event:NSEvent) {
        guard isShowing, state >= 0, !editingNatively, !busy, !drawingPickerSuspended, !nativeDrawingToolActive, !canvas.awaitingMove else { return }
        invalidateKeyboardDeleteSelection()
        guard let item else {
            canvas.select(nil)
            if pick == nil { onClearSelection?(state) }
            endPick()
            return
        }
        canvas.select(item)
        guard let action = pick else {
            canvas.beginMove(item,at:canvasWindow.convertPoint(toScreen:event.locationInWindow))
            if canvas.hasPointerGesture { watchRelease() }
            return
        }
        guard item.movable else {
            endPick()
            showNotice(item.name + " is view-only at this state. Choose Master to edit it.")
            return
        }
        switch action {
        case .hide:
            endPick()
            requestDelete(item)
        case .animate:
            endPick()
            let point = canvas.convert(event.locationInWindow,from:nil)
            showPresets(for:item,from:canvas,at:point)
        }
    }

    private func showPresets(for item:TimelineItem,from view:NSView,at point:NSPoint? = nil) {
        let menu = NSMenu(title:"Add animation")
        menu.autoenablesItems = false
        menu.command("Animate " + item.name,enabled:false) {}
        appendAnimationChoices(menu,item:item)
        menu.popUp(positioning:nil,at:point ?? NSPoint(x:0,y:view.bounds.height),in:view)
    }

    private func targetStillExists(_ item:TimelineItem,at index:Int,token:String?) -> Bool {
        index == state && scene?.token == token && isShowing && canTarget &&
            canvas.shown?.items.contains(where:{ $0.key == item.key && $0.movable }) == true
    }

    private func appendAnimationChoices(_ menu:NSMenu,item:TimelineItem) {
        let index = state, token = scene?.token
        func choices(_ title:String, _ kind:String, _ first:Int, _ names:[String]) -> NSMenu {
            let click = TimelinePresets.destinationClick(for:kind,at:index)
            let group = menu.section("\(title) · Click \(click)")
            for (offset,name) in names.enumerated().sorted(by:{ $0.element.localizedStandardCompare($1.element) == .orderedAscending }) {
                let id = first + offset
                if kind == "exit" && !TimelinePresets.supportsVisibility(id,exit:true) { continue }
                group.command(name) { [weak self] in
                    guard let self, self.targetStillExists(item,at:index,token:token) else { return }
                    self.onAddAnimation?(index,item,kind,id)
                }
            }
            return group
        }
        let visibilityIDs = 1...TimelinePresets.visibility.count
        let entrances = choices("Entrance","entrance",1,visibilityIDs.map { TimelinePresets.visibilityName($0,exit:false) })
        let firstEntrance = NSMenuItem(title:"A first entrance can hide this object on earlier clicks",action:nil,keyEquivalent:"")
        firstEntrance.isEnabled = false
        entrances.insertItem(.separator(),at:0)
        entrances.insertItem(firstEntrance,at:0)
        _ = choices("Emphasis","effect",54,TimelinePresets.emphasis)
        _ = choices("Motion Path","effect",86,TimelinePresets.paths)
        _ = choices("Exit","exit",1,visibilityIDs.map { TimelinePresets.visibilityName($0,exit:true) })
    }

    func actionsMenu(for item:TimelineItem) -> NSMenu {
        let menu = NSMenu(title:item.name)
        menu.autoenablesItems = false
        menu.command(item.name,enabled:false) {}
        let animations = menu.section("Add Animation")
        appendAnimationChoices(animations,item:item)
        let index = state, token = scene?.token
        menu.command("Delete Here · " + TimelinePresets.visibilityName(preferences.exit,exit:true),
                     enabled:item.movable && canTarget && state > 0 && onHide != nil) { [weak self] in
            guard let self, self.targetStillExists(item,at:index,token:token) else { return }
            self.requestDelete(item)
        }
        if onNativeObjectSelection != nil {
            menu.command("Select in PowerPoint",enabled:item.movable && canTarget) { [weak self] in
                guard let self, self.targetStillExists(item,at:index,token:token) else { return }
                self.invalidateKeyboardDeleteSelection()
                self.onNativeObjectSelection?(index,item)
            }
        }
        if !item.movable || !canTarget || onAddAnimation == nil { animations.supermenu?.items.first(where:{ $0.submenu === animations })?.isEnabled = false }
        return menu
    }

    private func writeDefault(_ change:(inout AnimationDefaults) -> Void) {
        var defaults = preferences
        change(&defaults); defaults.save(to:defaultsStore)
        onDefaultsChanged?(defaults)
    }

    // Also used by regression tests to exercise the same menu actions as the palette.
    func toolsMenu() -> NSMenu {
        let menu = NSMenu(title:"Timeline tools")
        menu.autoenablesItems = false
        if state >= 0 {
            menu.command("Draw with PowerPoint’s Insert Tool",enabled:!busy && !editingNatively,checked:nativeDrawingToolActive) { [weak self] in
                guard let self else { return }
                self.setNativeDrawingToolActive(!self.nativeDrawingToolActive)
            }
            menu.command("Add Animation…",enabled:canTarget && onAddAnimation != nil) { [weak self] in
                guard let self else { return }; self.beginPick(.animate,from:self.toolsButton ?? self.surface)
            }
            menu.command("Delete at This Click…",enabled:canTarget && state > 0 && onHide != nil) { [weak self] in
                guard let self else { return }; self.beginPick(.hide,from:self.surface)
            }
            let objects = menu.section("Select Object at This State")
            let index = state, token = scene?.token
            for item in (canvas.shown?.items ?? []).reversed() {
                objects.command(item.name,enabled:canTarget && item.movable,checked:item.key == canvas.selected) { [weak self] in
                    guard let self, self.targetStillExists(item,at:index,token:token) else { return }
                    self.invalidateKeyboardDeleteSelection()
                    self.onClearSelection?(index)
                    self.canvas.select(item)
                }
            }
            menu.addItem(.separator())
            menu.command("Native text and formatting edit the base slide",enabled:false) {}
            menu.addItem(.separator())
        }
        let prefs = preferences
        let move = menu.section("Drag · " + (prefs.move == "teleport" ? "Teleport" : "Motion Path"))
        move.command("Animated Motion Path",checked:prefs.move == "path") { [weak self] in self?.writeDefault { $0.move = "path" } }
        move.command("Sudden Teleport",checked:prefs.move == "teleport") { [weak self] in self?.writeDefault { $0.move = "teleport" } }
        for isExit in [false,true] {
            let current = isExit ? prefs.exit : prefs.entrance
            let group = menu.section((isExit ? "Delete · " : "Create · ") + TimelinePresets.visibilityName(current,exit:isExit))
            let ids = (1...TimelinePresets.visibility.count).filter { TimelinePresets.supportsVisibility($0,exit:isExit) }.sorted {
                TimelinePresets.visibilityName($0,exit:isExit).localizedStandardCompare(TimelinePresets.visibilityName($1,exit:isExit)) == .orderedAscending
            }
            for id in ids {
                group.command(TimelinePresets.visibilityName(id,exit:isExit),checked:id == current) { [weak self] in
                    self?.writeDefault { if isExit { $0.exit = id } else { $0.entrance = id } }
                }
            }
        }
        return menu
    }

    private func addToolsButton(_ rect:CGRect) {
        toolsButton = button("Tools","gearshape","Timeline tools and animation defaults",rect) { [weak self] in
            guard let self, let sender = self.toolsButton else { return }
            self.endPick()
            self.toolsMenu().popUp(positioning:nil,at:NSPoint(x:0,y:sender.bounds.height),in:sender)
        }
    }

    private func addAppendButton(_ rect:CGRect, iconOnly:Bool = false) {
        addStateButton = button(iconOnly ? "+" : "+ State",iconOnly ? "plus" : nil,"Add state after the last click",rect) { [weak self] in
            guard let self, !self.busy else { return }
            self.onAppend?()
        }
    }

    private let compactWrapWidth: CGFloat = 357
    private let cornerWrapWidth: CGFloat = 298

    private func paletteSize() -> NSSize {
        let limit = max(190, lastWindow.width-24)
        if message != nil { return NSSize(width:min(520,limit),height:72) }
        let size: NSSize
        switch mode {
        case .filmstrip:
            let ideal = CGFloat(min(scene?.states.count ?? 0,5)+1)*104+28
            let w = min(max(ideal,358),min(650,limit))
            let base:CGFloat = w < 350 ? 145 : 115
            size = NSSize(width:w,height:base)
        case .compact: size = NSSize(width:min(466,limit),height:limit < compactWrapWidth ? 78 : 48)
        case .badge: size = NSSize(width:min(306,limit),height:limit < cornerWrapWidth ? 72 : 40)
        }
        return NSSize(width:size.width,height:size.height+noticeHeight(width:size.width))
    }

    private var visibleNotice: String? {
        if editingNatively && state >= 0 {
            let status = state == 0 ? "PowerPoint edit · Start" : "PowerPoint edit · Click \(state)"
            return timelineNotice.map { status + "\n" + $0 } ?? status
        }
        let notice = timelineNotice ?? scene?.states.first { $0.index == state }?.notice
        if let hint = gestureHint { return notice.map { hint + "\n" + $0 } ?? hint }
        return notice
    }

    private func noticeHeight(width: CGFloat) -> CGFloat {
        guard let notice = visibleNotice else { return 0 }
        if mode != .filmstrip, timelineNotice == nil { return 27 }
        let font = NSFont.systemFont(ofSize:12)
        let h = (notice as NSString).boundingRect(with:NSSize(width:width-24,height:.greatestFiniteMagnitude),
            options:[.usesLineFragmentOrigin,.usesFontLeading],attributes:[.font:font]).height
        return min(72,ceil(h))+10
    }

    private func updateWindows() {
        guard isShowing, lastWindow.width > 0, !drawingPickerSuspended else { return }
        if state >= 0, canvas.shown != nil, scene != nil, lastSlide.width > 0, lastSlide.height > 0 {
            if let frame = backdropFrame, frame.width > 0, frame.height > 0 {
                if backdrop.frame != frame { backdrop.setFrame(frame,display:true) }
                if !backdrop.isVisible {
                    backdrop.orderFrontRegardless()
                    if canvasWindow.isVisible { backdrop.order(.below,relativeTo:canvasWindow.windowNumber) }
                }
            } else { backdrop.orderOut(nil) }
            if canvasWindow.frame != lastSlide { canvasWindow.setFrame(lastSlide,display:true) }
            if !canvasWindow.isVisible { canvasWindow.orderFrontRegardless() }
            canvasWindow.ignoresMouseEvents = nativeDrawingToolActive || editingNatively
            updateTextAperture()
        } else { hidePreview() }
        let size = paletteSize()
        let x = mode == .badge && message == nil ? lastWindow.maxX-size.width-12 : lastWindow.midX-size.width/2
        var rect = NSRect(x:x, y:lastWindow.minY+22, width:size.width, height:size.height)
        if let screen = NSScreen.screens.max(by: { $0.frame.intersection(lastWindow).area < $1.frame.intersection(lastWindow).area }) {
            let visible = screen.visibleFrame
            rect.origin.x = min(max(rect.minX,visible.minX),max(visible.minX,visible.maxX-rect.width))
            rect.origin.y = min(max(rect.minY,visible.minY),max(visible.minY,visible.maxY-rect.height))
        }
        if bar.frame != rect { bar.setFrame(rect,display:true) }
        if !bar.isVisible || canvasWindow.isVisible { bar.orderFrontRegardless() }
    }

    private func label(_ text: String, _ size: CGFloat, weight: NSFont.Weight = .regular) -> NSTextField {
        let l = NSTextField(labelWithString:text)
        l.font = .systemFont(ofSize:size,weight:weight); l.lineBreakMode = .byTruncatingTail
        l.isSelectable = false
        return l
    }

    private func button(_ text: String, _ icon: String?, _ help: String, _ frame: NSRect,
                        _ action: @escaping () -> Void) -> PaletteButton {
        let button = PaletteButton(text,symbol:icon,help:help,run:action)
        button.frame = frame; surface.addSubview(button)
        return button
    }

    @discardableResult
    private func stateReadout(_ frame: NSRect) -> NSButton {
        let control = button(titleForState(),nil,"Show selected state preview",frame) { [weak self] in
            guard let self = self else { return }
            if self.nativeDrawingToolActive { self.setNativeDrawingToolActive(false) }
            else { self.choose(max(0,self.state)) }
        }
        if nativeDrawingToolActive { control.toolTip = "Cancel PowerPoint placement" }
        control.isBordered = false
        control.font = .systemFont(ofSize:12,weight:.semibold)
        stateLabel = control
        return control
    }

    private func resetControls() {
        surface.subviews.forEach { $0.removeFromSuperview() }
        noticeField = nil; toolsButton = nil
        tiles = []; filmScroll = nil; filmContent = nil; slider = nil; stateLabel = nil
        progress = nil; addStateButton = nil
    }

    private func layoutBar(retainFilmPosition: Bool = false) {
        let oldViewport = retainFilmPosition ? filmScroll?.documentVisibleRect : nil
        let wasAtEnd = oldViewport.map { $0.maxX >= (filmContent?.bounds.maxX ?? 0) - 1 } ?? false
        resetControls()
        let size = paletteSize(), w = size.width
        surface.setFrameSize(size)
        if let message = message {
            let text = NSTextField(wrappingLabelWithString: message)
            text.font = .systemFont(ofSize:12); text.frame = NSRect(x:12,y:10,width:w-55,height:52)
            text.setAccessibilityRole(.staticText); surface.addSubview(text)
            _ = button("×","xmark","Close Timeline",NSRect(x:w-37,y:12,width:28,height:26)) { [weak self] in self?.closeRequested() }
            return
        }
        switch mode {
        case .filmstrip:
            let wraps = w < 350
            let toolsY: CGFloat = wraps ? 35 : 5
            let last = scene?.states.last?.index ?? 0
            let caption = scene?.awaitsInitialScan == false ? "Timeline · \(last) \(last == 1 ? "click" : "clicks")" : "Timeline"
            let title = label(w < 255 ? "Timeline" : caption,13,weight:.semibold)
            title.toolTip = caption
            title.frame = NSRect(x:13,y:9,width:wraps ? w-93 : w-250,height:21)
            surface.addSubview(title)
            let spinner = NSProgressIndicator(frame:NSRect(x:wraps ? 157 : title.frame.maxX+4,y:wraps ? 42 : 10,width:14,height:14))
            spinner.style = .spinning; spinner.controlSize = .small
            spinner.isDisplayedWhenStopped = false
            spinner.toolTip = "Updating native animation"
            spinner.setAccessibilityLabel("Updating native animation")
            surface.addSubview(spinner); progress = spinner
            addToolsButton(NSRect(x:wraps ? w-72 : w-217,y:5,width:27,height:25))
            addAppendButton(NSRect(x:wraps ? 8 : w-184,y:toolsY,width:77,height:25))
            _ = button("Scrub","slider.horizontal.3","Use compact scrubber",NSRect(x:wraps ? 88 : w-105,y:toolsY,width:31,height:25)) { [weak self] in self?.sized(.compact) }
            _ = button("Mini","rectangle.compress.vertical","Shrink to corner",NSRect(x:wraps ? 122 : w-73,y:toolsY,width:31,height:25)) { [weak self] in self?.sized(.badge) }
            _ = button("×","xmark","Close Timeline",NSRect(x:w-37,y:5,width:27,height:25)) { [weak self] in self?.closeRequested() }
            let slot:CGFloat = min(101,max(69,(w-26)/CGFloat(max(2,min((scene?.states.count ?? 0)+1,6)))))
            let y:CGFloat = wraps ? 62 : 32, height:CGFloat = 76
            let master = FrameButton(index:-1,title:"Master",image:scene?.master) { [weak self] in self?.choose($0) }
            master.frame = NSRect(x:8,y:y,width:slot,height:height); master.chosen = state == -1
            surface.addSubview(master); tiles.append(master)
            let split = NSBox(frame:NSRect(x:slot+12,y:y+2,width:1,height:height-6))
            split.boxType = .separator; surface.addSubview(split)
            let scroll = NSScrollView(frame:NSRect(x:slot+17,y:y,width:w-slot-24,height:height+2))
            scroll.drawsBackground = false; scroll.hasHorizontalScroller = true; scroll.scrollerStyle = .overlay
            scroll.autohidesScrollers = true; scroll.borderType = .noBorder
            let container = FlippedView(frame:NSRect(x:0,y:0,width:max(scroll.bounds.width,CGFloat(scene?.states.count ?? 0)*slot),height:height))
            for (offset, frame) in (scene?.states ?? []).enumerated() {
                let tile = FrameButton(index:frame.index,title:frame.title,image:frame.image) { [weak self] in self?.choose($0) }
                tile.frame = NSRect(x:CGFloat(offset)*slot,y:0,width:slot-2,height:height)
                tile.chosen = state == frame.index; container.addSubview(tile); tiles.append(tile)
            }
            scroll.documentView = container; surface.addSubview(scroll)
            filmScroll = scroll; filmContent = container
            if let viewport = oldViewport {
                let end = max(0,container.bounds.width - scroll.contentView.bounds.width)
                let x = wasAtEnd ? end : min(viewport.minX,end)
                scroll.contentView.scroll(to:NSPoint(x:x,y:0))
                scroll.reflectScrolledClipView(scroll.contentView)
            } else if let selected = tiles.first(where: { $0.frameIndex == state && state >= 0 }) {
                container.scrollToVisible(selected.frame)
            }
        case .compact:
            let wraps = w < compactWrapWidth
            let y:CGFloat = wraps ? 41 : 9, toolsY:CGFloat = wraps ? 7 : 9
            _ = button("Master",nil,"Return to ordinary slide editing",NSRect(x:8,y:y,width:61,height:29)) { [weak self] in self?.choose(-1) }
            let readout = stateReadout(NSRect(x:69,y:y,width:52,height:29))
            let maxState = scene?.states.last?.index ?? 0
            let strip = StateSlider(value:Double(max(0,state)),minValue:0,maxValue:Double(max(1,maxState)),target:self,action:#selector(scrub(_:)))
            strip.isContinuous = true
            strip.setAccessibilityLabel("Timeline state"); strip.toolTip = "Drag to a state"
            strip.frame = NSRect(x:123,y:y+2,width:w-(wraps ? 134 : 290),height:27); surface.addSubview(strip); slider = strip
            addAppendButton(NSRect(x:w-164,y:toolsY,width:28,height:28),iconOnly:true)
            addToolsButton(NSRect(x:w-132,y:toolsY,width:27,height:28))
            _ = button("Full","film","Expand filmstrip",NSRect(x:w-100,y:toolsY,width:30,height:28)) { [weak self] in self?.sized(.filmstrip) }
            _ = button("Mini","rectangle.compress.vertical","Shrink to corner",NSRect(x:w-68,y:toolsY,width:30,height:28)) { [weak self] in self?.sized(.badge) }
            _ = button("×","xmark","Close Timeline",NSRect(x:w-35,y:toolsY,width:25,height:28)) { [weak self] in self?.closeRequested() }
            if scene?.awaitsInitialScan == true, state == -1 {
                strip.removeFromSuperview(); readout.removeFromSuperview(); slider = nil; stateLabel = nil
                _ = button("View states",nil,"Read click states from PowerPoint",NSRect(x:72,y:y,width:88,height:29)) { [weak self] in self?.choose(0) }
            }
            updateCompactLabels()
        case .badge:
            let y:CGFloat = 5, right = w - 7
            let wraps = w < cornerWrapWidth
            let toolsY:CGFloat = wraps ? 36 : y
            _ = button("Master",nil,"Return to ordinary slide editing",NSRect(x:6,y:y,width:61,height:29)) { [weak self] in self?.choose(-1) }
            let previous = button("‹","chevron.left","Previous state",NSRect(x:71,y:y,width:25,height:29)) { [weak self] in
                guard let self = self else { return }; self.choose(max(-1,self.state-1))
            }
            previous.isEnabled = state >= 0
            let nextX = wraps ? right-26 : right-151
            stateReadout(NSRect(x:97,y:y,width:nextX-98,height:29))
            let next = button("›","chevron.right","Next state",NSRect(x:nextX,y:y,width:26,height:29)) { [weak self] in
                guard let self = self else { return }; self.choose(self.state+1)
            }
            next.isEnabled = state < (scene?.states.last?.index ?? 0)
            addAppendButton(NSRect(x:right-122,y:toolsY,width:28,height:29),iconOnly:true)
            addToolsButton(NSRect(x:right-90,y:toolsY,width:26,height:29))
            _ = button("Full","film","Expand filmstrip",NSRect(x:right-62,y:toolsY,width:28,height:29)) { [weak self] in self?.sized(.filmstrip) }
            _ = button("×","xmark","Close Timeline",NSRect(x:right-30,y:toolsY,width:26,height:29)) { [weak self] in self?.closeRequested() }
        }
        updateNotice()
        refreshBusy()
    }

    private func updateNotice() {
        let size = paletteSize()
        surface.setFrameSize(size)
        guard let notice = visibleNotice else {
            noticeField?.removeFromSuperview()
            noticeField = nil
            return
        }
        let field = noticeField ?? NSTextField(wrappingLabelWithString:notice)
        if noticeField == nil { surface.addSubview(field); noticeField = field }
        field.stringValue = notice
        let compact = mode != .filmstrip && timelineNotice == nil
        field.maximumNumberOfLines = compact ? 1 : 0
        field.lineBreakMode = compact ? .byTruncatingTail : .byWordWrapping
        field.font = .systemFont(ofSize:12)
        field.textColor = .secondaryLabelColor
        let height = noticeHeight(width:size.width)
        field.frame = NSRect(x:12,y:size.height-height+3,width:size.width-24,height:height-8)
        field.toolTip = notice
        field.setAccessibilityLabel(notice)
    }

    @objc private func scrub(_ s: StateSlider) {
        let index = Int(s.doubleValue.rounded())
        if s.isScrubbing {
            guard s.lastRequested != index else { return }
            s.lastRequested = index
        }
        s.doubleValue = Double(index)
        choose(index)
    }
}

private extension CGRect {
    var area: CGFloat { isNull || isInfinite ? 0 : max(0,width)*max(0,height) }
}
