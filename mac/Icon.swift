import AppKit

// Draw the same vector artwork at each native icon resolution.
let directory = URL(fileURLWithPath:CommandLine.arguments[1],isDirectory:true)
for n in [16,32,128,256,512] {
    for scale in [1,2] {
        let pixels = n * scale
        let bitmap = NSBitmapImageRep(bitmapDataPlanes:nil,pixelsWide:pixels,pixelsHigh:pixels,bitsPerSample:8,samplesPerPixel:4,hasAlpha:true,isPlanar:false,colorSpaceName:.deviceRGB,bytesPerRow:0,bitsPerPixel:0)!
        let context = NSGraphicsContext(bitmapImageRep:bitmap)!
        NSGraphicsContext.saveGraphicsState()
        NSGraphicsContext.current = context
        context.cgContext.scaleBy(x:CGFloat(pixels)/512,y:CGFloat(pixels)/512)
        let box = NSRect(x:38,y:38,width:436,height:436)
        NSColor(srgbRed:0.06,green:0.36,blue:0.38,alpha:1).setFill()
        NSBezierPath(roundedRect:box,xRadius:99,yRadius:99).fill()
        NSColor(srgbRed:0.91,green:0.97,blue:0.90,alpha:1).setStroke()
        let route = NSBezierPath()
        route.lineWidth = 19; route.lineCapStyle = .round; route.lineJoinStyle = .round
        route.move(to:NSPoint(x:108,y:183)); route.line(to:NSPoint(x:248,y:320)); route.line(to:NSPoint(x:399,y:218)); route.stroke()
        for p in [NSPoint(x:108,y:183),NSPoint(x:399,y:218)] {
            NSColor(srgbRed:0.91,green:0.97,blue:0.9,alpha:1).setFill()
            NSBezierPath(ovalIn:NSRect(x:p.x-24,y:p.y-24,width:48,height:48)).fill()
        }
        NSColor(srgbRed:0.99,green:0.63,blue:0.29,alpha:1).setFill()
        NSBezierPath(roundedRect:NSRect(x:218,y:290,width:60,height:60),xRadius:12,yRadius:12).fill()
        NSGraphicsContext.restoreGraphicsState()
        let suffix = scale == 2 ? "@2x" : ""
        let path = directory.appendingPathComponent("icon_\(n)x\(n)\(suffix).png")
        try bitmap.representation(using:.png,properties:[:])!.write(to:path)
    }
}
