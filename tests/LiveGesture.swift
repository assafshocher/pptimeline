import AppKit
import Foundation

// Run only against a disposable copy of the animated Packet example. This driver
// sends local AppKit responder events and never moves the system mouse.
@main
struct LiveGesture {
    static func main() {
        do {
            _ = NSApplication.shared
            NSApp.setActivationPolicy(.accessory)
            NSApp.finishLaunching()
            try exercise()
        } catch {
            FileHandle.standardError.write(Data(("FAIL: " + error.localizedDescription + "\n").utf8))
            exit(EXIT_FAILURE)
        }
    }

    static func require(_ condition: Bool, _ message: String) throws {
        if !condition { throw HostError(message) }
    }

    static func packet(in scene: TimelineScene, at index: Int) throws -> TimelineItem {
        let matches = scene.states.first { $0.index == index }?.items.filter { $0.name == "Packet" } ?? []
        guard matches.count == 1, let packet = matches.first else {
            throw HostError("Expected exactly one visible Packet at state \(index).")
        }
        return packet
    }

    static func near(_ a: CGPoint, _ b: CGPoint) -> Bool {
        hypot(a.x-b.x,a.y-b.y) < 0.2
    }

    static func fixture(_ bridge: PowerPointBridge) throws -> HostGeometry {
        guard let geometry = try bridge.geometry() else {
            throw HostError("Open the disposable fixture in Normal view.")
        }
        let name = URL(fileURLWithPath:geometry.document).lastPathComponent
        try require(["Gesture QA.pptx","Fixture.pptx"].contains(name),
                    "Active presentation must be Gesture QA.pptx or Fixture.pptx. No gesture was sent.")
        return geometry
    }

    static func exercise() throws {
        let bridge = try PowerPointBridge()
        defer { bridge.cleanup() }
        let host = try fixture(bridge)
        let scene = try bridge.scene()
        let before = try [0,1,2].map { try packet(in:scene,at:$0) }
        let middle = before[1]
        try require(middle.movable, "Packet at state 1 is view-only.")
        let delta = CGPoint(x:middle.rect.midX < scene.size.width/2 ? 27 : -27,
                            y:middle.rect.midY < scene.size.height/2 ? 18 : -18)
        let target = CGPoint(x:middle.rect.minX+delta.x,y:middle.rect.minY+delta.y)

        let ui = TimelineUI()
        defer { ui.hide() }
        let frames = host.frames(slideSize:scene.size)
        let rightEdge = NSScreen.screens.map { $0.frame.maxX }.max() ?? frames.window.maxX
        let offset = rightEdge + 150 - frames.window.minX
        ui.present(scene:scene,state:1,slideFrame:frames.paper.offsetBy(dx:offset,dy:0),
                   windowFrame:frames.window.offsetBy(dx:offset,dy:0))
        // Dispatch only within the offscreen state canvas. Exercise the default
        // route used when someone grabs the displayed object directly.
        NSApp.windows.filter { $0.title == "SlideFlow Timeline" }.forEach { $0.orderOut(nil) }
        guard let window = NSApp.windows.first(where:{
            $0.title == "SlideFlow state" && $0.isVisible && !$0.ignoresMouseEvents
        }), let view = window.contentView else { throw HostError("Could not find the interactive state canvas.") }
        let sample = CGPoint(x:middle.rect.midX*frames.paper.width/scene.size.width,
                             y:middle.rect.midY*frames.paper.height/scene.size.height)

        var callbacks = 0, commits = 0
        var outcome: Result<TimelineScene,Error>?
        ui.onMove = { index, item, point in
            callbacks += 1
            outcome = Result {
                try require(callbacks == 1 && index == 1 && item.key == middle.key,
                            "The gesture reported a different state or object, or fired twice.")
                try require(near(point,target), "The production drag converted screen coordinates incorrectly.")
                try require(try fixture(bridge).key == host.key, "The active slide switched before the gesture.")
                try bridge.move(scene:scene,state:index,item:item,target:point)
                commits += 1
                return try bridge.scene()
            }
        }
        func event(_ type: NSEvent.EventType, _ p: CGPoint, _ n: Int) throws -> NSEvent {
            let point = view.convert(p,to:nil)
            guard let e = NSEvent.mouseEvent(with:type,location:point,modifierFlags:[],
                    timestamp:ProcessInfo.processInfo.systemUptime,windowNumber:window.windowNumber,
                    context:nil,eventNumber:n,clickCount:1,pressure:type == .leftMouseUp ? 0 : 1) else {
                throw HostError("Could not construct a local AppKit pointer event.")
            }
            return e
        }
        let finish = CGPoint(x:sample.x+delta.x*frames.paper.width/scene.size.width,
                             y:sample.y+delta.y*frames.paper.height/scene.size.height)
        window.sendEvent(try event(.leftMouseDown,sample,1))
        window.sendEvent(try event(.leftMouseDragged,finish,2))
        try require(callbacks == 0, "PowerPoint received a mutation before mouse-up.")
        window.sendEvent(try event(.leftMouseUp,finish,3))
        guard let outcome else { throw HostError("The production canvas did not emit a move on mouse-up.") }
        let after = try outcome.get()
        try require(callbacks == 1 && commits == 1, "The gesture must commit exactly one PowerPoint edit.")
        try require(try fixture(bridge).key == host.key, "PowerPoint switched away during the gesture.")
        try require(after.states.count == scene.states.count, "The drag changed the state count.")
        try require(near(try packet(in:after,at:1).rect.origin,target), "PowerPoint did not retain the new pose.")
        for index in [0,2] {
            try require(near(try packet(in:after,at:index).rect.origin,before[index].rect.origin),
                        "PowerPoint changed Packet at neighboring state \(index).")
        }
        print("PASS: a local AppKit drag committed one native PowerPoint move at state 1; states 0 and 2 retained their positions.")
    }
}
