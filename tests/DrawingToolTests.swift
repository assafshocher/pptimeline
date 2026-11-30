import AppKit

// These are semantic AX roles and controls from the native PowerPoint Insert
// menu and ribbon. This test needs no Office instance or accessibility grants.
@main enum DrawingToolTests {
    static func main() throws {
        let item = { (title:String) in DrawingControl(role:kAXMenuItemRole,title:title) }
        let root = DrawingControl(role:kAXMenuBarItemRole,title:"Insert")
        let menu = DrawingControl(role:kAXMenuRole,title:"")
        let insertShapes = [menu,item("Basic Shapes"),menu,item("Shape"),menu,root]
        for name in ["Rectangle", "Oval", "Double Arrow"] {
            precondition(DrawingCommand.singlePlacement(item(name),ancestors:insertShapes))
        }
        precondition(DrawingCommand.singlePlacement(item("Text Box"),ancestors:[menu,root]))
        precondition(!DrawingCommand.singlePlacement(item("Table…"),ancestors:[menu,root]))
        precondition(!DrawingCommand.singlePlacement(item("Rectangle"),ancestors:[menu,item("Motion Path")]))
        precondition(!DrawingCommand.singlePlacement(DrawingControl(role:kAXMenuItemRole,title:"Basic Shapes",submenu:true),ancestors:insertShapes))
        precondition(!DrawingCommand.singlePlacement(DrawingControl(role:kAXMenuItemRole,title:"Rectangle",enabled:false),ancestors:insertShapes))
        precondition(!DrawingCommand.singlePlacement(item("Freeform: Scribble"),ancestors:insertShapes))
        precondition(!DrawingCommand.singlePlacement(item("Curve"),ancestors:insertShapes))
        let gallery = DrawingControl(role:kAXGroupRole,title:"",identifier:"ShapesInsertGallery")
        precondition(DrawingCommand.singlePlacement(DrawingControl(role:kAXButtonRole,title:"Rectangle"),ancestors:[gallery]))
        precondition(!DrawingCommand.singlePlacement(DrawingControl(role:kAXStaticTextRole,title:"Rectangle"),ancestors:[gallery]))
        precondition(!DrawingCommand.singlePlacement(item("Rectangle"),ancestors:[item("Change Shape"),gallery]))
        precondition(!DrawingCommand.singlePlacement(item("Edit Shape"),ancestors:[gallery]))
        precondition(!DrawingCommand.singlePlacement(item("Block Arrows"),ancestors:[gallery]))
        let insertGroup = DrawingControl(role:kAXGroupRole,title:"Insert Shapes")
        precondition(DrawingCommand.singlePlacement(item("Triangle"),ancestors:[menu,insertGroup]))
        precondition(!DrawingCommand.singlePlacement(DrawingControl(role:kAXButtonRole,title:"More Options"),ancestors:[insertGroup]))
        precondition(DrawingCommand.checkedTextBox(DrawingControl(role:kAXCheckBoxRole,title:"Text Box",checked:true)))
        precondition(DrawingCommand.checkedTextBox(DrawingControl(role:kAXCheckBoxRole,title:"Zone de texte",identifier:"TextBoxInsert",checked:true)))
        precondition(DrawingCommand.checkedTextBox(DrawingControl(role:kAXCheckBoxRole,title:"T",identifier:"TextBoxInsertVertical",checked:true)))
        precondition(!DrawingCommand.checkedTextBox(DrawingControl(role:kAXButtonRole,title:"Text Box",identifier:"TextBoxInsertMenu",checked:true)))
        precondition(!DrawingCommand.checkedTextBox(DrawingControl(role:kAXCheckBoxRole,title:"Text Box")))
        precondition(!DrawingCommand.checkedTextBox(DrawingControl(role:kAXCheckBoxRole,title:"Text Box",enabled:false,checked:true)))

        let press = DrawingPress(point:CGPoint(x:440,y:385),click:251,keys:19,ticket:UUID())
        var release=press;release.point.x += 1
        precondition(press.matches(release))
        release.point.y += 17; precondition(!press.matches(release))
        release=press;release.keys += 1; precondition(!press.matches(release))
        release=press;release.click += 1; precondition(!press.matches(release))
        release=press;release.ticket=UUID(); precondition(!press.matches(release))
        try checkNativeProbe()
        print("PASS native drawing menu and gallery choices, checked ribbon text, non-drawing commands and stale release guards")
    }

    static func checkNativeProbe() throws {
        let input = DrawingInput(ticket:UUID(),window:71,state:2,clicks:9,keys:48)
        let next = DrawingInput(ticket:input.ticket,window:71,state:2,clicks:10,keys:48)
        var queue = DrawingProbeQueue()
        precondition(queue.take(current:input,ready:true) == nil)
        queue.pending = input
        precondition(queue.take(current:input,ready:false) == nil && queue.pending == input)
        precondition(queue.take(current:input,ready:true) == input)
        queue.pending = next
        precondition(queue.take(current:next,ready:true) == nil && queue.pending == next)
        queue.checking = false
        precondition(queue.take(current:next,ready:true) == next)
        queue.checking = false
        precondition(queue.take(current:next,ready:true) == nil)
        for stale in [
            DrawingInput(ticket:UUID(),window:71,state:2,clicks:9,keys:48),
            DrawingInput(ticket:input.ticket,window:72,state:2,clicks:9,keys:48),
            DrawingInput(ticket:input.ticket,window:71,state:3,clicks:9,keys:48),
            DrawingInput(ticket:input.ticket,window:71,state:2,clicks:9,keys:49), next
        ] {
            queue.pending = input
            precondition(queue.take(current:stale,ready:true) == nil && queue.pending == nil)
        }

        let folder = FileManager.default.temporaryDirectory.appendingPathComponent(UUID().uuidString)
        try FileManager.default.createDirectory(at:folder,withIntermediateDirectories:false)
        defer { try? FileManager.default.removeItem(at:folder) }
        var calls:[String] = [], result = 1
        let bridge = PowerPointBridge(folder:folder) { name,args,_ in
            precondition(args == [folder.path])
            calls.append(name)
            if name == "TLBeginInsert" { return 1 }
            precondition(name == "TLNativeDrawingTool")
            if result < 0 { throw HostError("Unavailable") }
            return result
        }
        precondition(!bridge.drawingToolIsPressed() && calls.isEmpty)
        let scene = TimelineScene(token:"test",size:CGSize(width:640,height:360),master:nil,states:[],
                                  background:.white,backgroundImage:nil)
        try bridge.beginInsertion(scene:scene,state:0)
        precondition(bridge.drawingToolIsPressed())
        result = 0; precondition(!bridge.drawingToolIsPressed())
        result = -1; precondition(!bridge.drawingToolIsPressed())
        precondition(calls == ["TLBeginInsert","TLNativeDrawingTool","TLNativeDrawingTool","TLNativeDrawingTool"])
        print("PASS native ribbon query is scoped to a watched slide and consumes each input once")
    }
}
