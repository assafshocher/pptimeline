import AppKit

@main struct FullscreenMasterTest {
    static func main() {
        let screen = CGRect(x:0,y:0,width:1920,height:1080)
        func window(_ id:Int, _ name:String, _ rect:CGRect, _ level:Int=0) -> [String:Any] {
            [kCGWindowNumber as String:id,kCGWindowOwnerPID as String:42,
             kCGWindowLayer as String:level,kCGWindowBounds as String:rect.dictionaryRepresentation,
             kCGWindowName as String:name]
        }
        let toolbar = window(11,"",CGRect(x:0,y:0,width:1920,height:54),3)
        let editor = window(12,"Packet delivery",screen)
        for name in ["Packet delivery",""] {
            let fullscreen = window(12,name,screen)
            let initial = PowerPointWindow.document(in:[toolbar,fullscreen],pid:42,attachedTo:nil,
                                                   displays:[screen],screenTop:screen.maxY)
            precondition(initial?.id == 12)
        }
        let showing = window(13,"PowerPoint Slide Show",screen)
        precondition(PowerPointWindow.document(in:[showing,editor],pid:42,attachedTo:12,
                                               displays:[screen],screenTop:screen.maxY)==nil)
        print("PASS full-screen Normal view at first launch and suspension during Slide Show")
    }
}
