import AppKit

// Build with the production Swift files using -D TIMELINE_TESTS.
@main
struct PaletteModes {
    static func main() throws {
        let app = NSApplication.shared
        app.setActivationPolicy(.prohibited)
        let ui = TimelineUI()
        let panels = Mirror(reflecting: ui).children.compactMap { $0.value as? NSPanel }
        guard panels.count == 3, let bar = panels.first(where: { $0.title == "PPTimeline" }) else {
            throw HostError("Expected the palette, canvas, and backdrop")
        }
        for panel in panels {
            panel.alphaValue = 0
            panel.ignoresMouseEvents = true
        }
        defer { ui.hide() }
        let overlays = panels.filter { $0 !== bar }
        let host = NSRect(x: 0, y: 0, width: 1024, height: 700)
        let paper = NSRect(x: 100, y: 140, width: 800, height: 450)
        let image = NSImage(size: paper.size)
        let states = ["Start", "After click 1", "After click 2"].enumerated().map {
            TimelineState(index: $0.offset, title: $0.element, image: image, items: [])
        }
        let scene = TimelineScene(token: "QA", size: paper.size, master: image, states: states,
                                  background: .white, backgroundImage: nil)
        var chosen: [Int] = []
        var closed = 0
        var appended = 0
        ui.onAppend = { appended += 1 }
        ui.onState = {
            chosen.append($0)
            ui.present(scene:scene,state:$0,slideFrame:paper,windowFrame:host)
        }
        ui.onClose = { closed += 1 }
        ui.setBackdropFrame(host.insetBy(dx: 30, dy: 30))

        func check(_ value: Bool, _ message: String) throws {
            if !value { throw HostError(message) }
        }
        func views(_ root: NSView) -> [NSView] { [root] + root.subviews.flatMap(views) }
        func controls() -> [NSView] { bar.contentView.map(views) ?? [] }
        func button(_ help: String) throws -> NSButton {
            guard let b = controls().compactMap({ $0 as? NSButton }).first(where: { $0.toolTip == help }) else {
                throw HostError("Missing control: " + help)
            }
            return b
        }
        func press(_ help: String) throws {
            let b = try button(help)
            try check(b.isEnabled && b.sendAction(b.action, to: b.target), "Could not press " + help)
        }
        func overlay(_ expected: Bool, _ at: String) throws {
            try check(bar.isVisible && overlays.allSatisfy { $0.isVisible == expected }, "Wrong visibility " + at)
        }
        func readout(_ value: String) -> Bool {
            controls().compactMap { $0 as? NSButton }.contains { $0.toolTip == "Show selected state preview" && $0.title == value }
        }
        func verifySmallAppend(atWidths widths:[CGFloat]) throws {
            for width in widths {
                ui.setGeometry(slideFrame:paper,windowFrame:NSRect(x:0,y:0,width:width,height:host.height))
                let add = try button("Add state after the last click")
                guard let row = add.superview else { throw HostError("Missing add button row") }
                let otherControls = row.subviews.compactMap { $0 as? NSControl }.filter { $0 !== add }
                try check(row.bounds.contains(add.frame) && otherControls.allSatisfy { !$0.frame.intersects(add.frame) },
                          "Add State clipped or overlapping another control at window width \(width)")
                let before = appended
                try press("Add state after the last click")
                try check(appended == before + 1, "Add State failed to append once")
                ui.setBusy(true)
                try check(!add.isEnabled, "Small Add State should wait for a pending write")
                _ = add.sendAction(add.action,to:add.target)
                try check(appended == before + 1, "Busy Add State issued a write")
                ui.setBusy(false)
                try check(add.isEnabled, "Add State did not recover after the write")
            }
            ui.setGeometry(slideFrame:paper,windowFrame:host)
        }
        ui.present(scene: scene, state: -1, slideFrame: paper, windowFrame: host)
        let full = bar.frame.height
        try overlay(false, "initial Master")
        ui.setBusy(true)
        try check(!(try button("Add state after the last click")).isEnabled, "State creation was enabled during a pending write")
        try press("After click 1")
        ui.setBusy(false)
        try overlay(true, "filmstrip click 1")
        try press("Master")
        try overlay(false, "filmstrip Master")
        try press("Start")
        try overlay(true, "filmstrip Start")

        try press("Use compact scrubber")
        let compact = bar.frame.height
        try verifySmallAppend(atWidths:[214,380,381,1024])
        guard let slider = controls().compactMap({ $0 as? NSSlider }).first else { throw HostError("Missing slider") }
        try check(compact < full && readout("0 / 2"), "Missing compact mode or Start label")
        ui.setBusy(true)
        slider.doubleValue = 2
        try check(slider.isEnabled && slider.sendAction(slider.action, to: slider.target) && readout("2 / 2"), "Busy scrubber failed")
        try check(controls().compactMap { $0 as? NSSlider }.first === slider, "State change replaced tracking slider")
        ui.setBusy(false)
        try overlay(true, "compact click 2")
        try press("Return to ordinary slide editing")
        try overlay(false, "compact Master")

        try press("Shrink to corner")
        try check(bar.frame.height < compact && readout("M / 2"), "Missing corner mode")
        try verifySmallAppend(atWidths:[214,321,322,1024])
        try check(!(try button("Previous state")).isEnabled, "Previous should stop at Master")
        try press("Next state")
        try check(readout("0 / 2"), "Next from Master did not reach Start")
        try press("Next state")
        try check(readout("1 / 2"), "Next from Start did not reach click 1")
        try press("Previous state")
        try check(readout("0 / 2"), "Previous did not return to Start")
        try press("Return to ordinary slide editing")
        try overlay(false, "corner Master")
        try press("Expand filmstrip")
        try check(bar.frame.height == full, "Expand did not restore the filmstrip")
        try press("After click 2")
        try overlay(true, "expanded click 2")
        try press("Close Timeline")
        try check(panels.allSatisfy { !$0.isVisible }, "Close left a panel on screen")
        try check(closed == 1 && chosen == [1,-1,0,2,-1,0,1,0,-1,2], "Unexpected callbacks")
        try check(!app.isActive && app.keyWindow == nil, "Test took focus")
        print("PASS filmstrip, compact and corner controls, including Add State at narrow and full widths, pending writes, navigation and Close.")
    }
}
