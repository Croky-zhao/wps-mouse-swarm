import Foundation
import AppKit
import WebKit
#if RECORD
import ScreenCaptureKit
import AVFoundation
#endif
func say(_ s:String) { FileHandle.standardOutput.write(Data((s+"\n").utf8)) }
let args=CommandLine.arguments
let target=args[1]
let recording=args.count>2
func spreadsheet() -> (CGWindowID,CGRect)? {
 let windows=CGWindowListCopyWindowInfo([.optionOnScreenOnly,.excludeDesktopElements],0) as! [[String:Any]]
 for w in windows where (w["kCGWindowLayer"] as? Int ?? -1)==0 {
  let title=w["kCGWindowName"] as? String ?? ""
  if !title.isEmpty && !title.contains(target){ continue }
  guard let pid=w["kCGWindowOwnerPID"] as? Int32,NSRunningApplication(processIdentifier:pid)?.bundleIdentifier=="com.kingsoft.wpsoffice.mac" else { continue }
  if let r=CGRect(dictionaryRepresentation:w["kCGWindowBounds"] as! CFDictionary),r.width>550 {
    if title.isEmpty {
      if recording { continue }
      let env=ProcessInfo.processInfo.environment
      guard let x=Double(env["SWARM_LEFT"] ?? ""),let y=Double(env["SWARM_TOP"] ?? ""), abs(r.minX-x)<10,abs(r.minY-y)<115 else{continue}
    }
    return (w["kCGWindowNumber"] as! CGWindowID,r)}
 }
 return nil
}
#if RECORD
final class Monitor: NSObject, SCRecordingOutputDelegate, SCStreamDelegate {
 func recordingOutputDidStartRecording(_ output:SCRecordingOutput){say("recording")}
 func recordingOutputDidFinishRecording(_ output:SCRecordingOutput){say("finished");exit(0)}
 func recordingOutput(_ output:SCRecordingOutput,didFailWithError error:Error){say("record error \(error)");exit(4)}
 func stream(_ stream:SCStream,didStopWithError error:Error){say("capture error \(error)");exit(5)}
}
#endif
@MainActor final class Layer: NSObject,WKNavigationDelegate {
 #if RECORD
 let mon=Monitor()
 var stream:SCStream?
 var rec:SCRecordingOutput?
 #endif
 var web:WKWebView!
 var panel:NSPanel!
 var rect=CGRect.zero
 var id:CGWindowID=0
 var ending=false
 func start(){
  if recording && !CGPreflightScreenCaptureAccess() {
   say("请先在系统设置中允许录屏，或取消 --record 只运行演示。");exit(8)
  }
  guard let (n,r)=spreadsheet() else {say("error no workbook window");exit(1)}
  rect=r; id=n
  let f=NSRect(x:r.minX,y:NSScreen.screens.first!.frame.height-r.maxY,width:r.width,height:r.height)
  panel=NSPanel(contentRect:f,styleMask:[.borderless,.nonactivatingPanel],backing:.buffered,defer:false)
  panel.backgroundColor = .clear;panel.isOpaque=false;panel.hasShadow=false;panel.ignoresMouseEvents=true
  panel.hidesOnDeactivate=false;panel.level = .normal;panel.isFloatingPanel=false
  panel.collectionBehavior=[.transient,.ignoresCycle,.fullScreenAuxiliary,.moveToActiveSpace]
  panel.title="Mouse Swarm"
  let config=WKWebViewConfiguration()
  config.websiteDataStore = .nonPersistent()
  web=WKWebView(frame:CGRect(origin:.zero,size:r.size),configuration:config)
  web.setValue(false, forKey:"drawsBackground")
  web.navigationDelegate=self; panel.contentView=web
  panel.order(.above,relativeTo:Int(id))
  guard let html=try? String(contentsOfFile:"overlay.html",encoding:.utf8) else {say("缺少 overlay.html");exit(9)}
  web.loadHTMLString(html,baseURL:nil)
  Timer.scheduledTimer(withTimeInterval:0.16,repeats:true){ [weak self] _ in
   MainActor.assumeIsolated {
    guard let me=self, !me.ending else{return}
    guard let (n,r)=spreadsheet(),n==me.id, abs(r.minX-me.rect.minX)<3,abs(r.minY-me.rect.minY)<3,r.size==me.rect.size else {say("演示窗口发生变化");exit(7)}
    if NSWorkspace.shared.frontmostApplication?.bundleIdentifier=="com.kingsoft.wpsoffice.mac" {
     if let list=CGWindowListCopyWindowInfo(.optionOnScreenOnly,0) as? [[String:Any]], let first=list.first(where:{let idx=$0["kCGWindowNumber"] as? Int;return idx==Int(n)||idx==me.panel.windowNumber}),first["kCGWindowNumber"] as? Int == Int(n) { me.panel.order(.above,relativeTo:Int(n)) }
    }
   }
  }
 }
 func webView(_ view:WKWebView,didFinish nav:WKNavigation!){
  Task {
   do {
    let ready=try await view.evaluateJavaScript("typeof drawSteps==='function' && document.querySelectorAll('.ms-cursor').length")
    say("overlay \(ready ?? 0) \(panel.windowNumber) target \(id)")
    guard (ready as? Int) == 16 else {say("光标层加载失败");exit(3)}
    #if RECORD
    if recording {try await self.capture()}
    #endif
    say("ready \(Int(rect.minX)) \(Int(rect.minY)) \(Int(rect.width)) \(Int(rect.height))")
    DispatchQueue.global().async {
     while let line=readLine(){
      if line=="end"{break}
      DispatchQueue.main.async{
       if !self.ending {self.web.evaluateJavaScript("drawSteps("+line+")"){_,err in if let e=err{say("JS error \(e)");exit(9)}}}
      }
     }
     DispatchQueue.main.async {self.stop()}
    }
   }catch{say("error \(error)");exit(3)}
  }
 }
 #if RECORD
 func capture() async throws {
  try await Task.sleep(nanoseconds:200000000)
  let share=try await SCShareableContent.excludingDesktopWindows(true,onScreenWindowsOnly:true)
  let windows=share.windows.filter{$0.windowID==id || $0.windowID==CGWindowID(panel.windowNumber)}
  guard windows.count==2,let display=share.displays.first(where:{$0.frame.contains(CGPoint(x:rect.midX,y:rect.midY))}) else {say("error windows \(windows.count)");exit(2)}
  guard display.frame.contains(rect) else {say("录屏时请把 WPS 窗口完全放在同一块屏幕内");exit(7)}
  let filter=SCContentFilter(display:display,including:windows)
  let c=SCStreamConfiguration()
  c.capturesAudio=false;c.showsCursor=false;c.queueDepth=5
  c.sourceRect=CGRect(x:rect.minX-display.frame.minX,y:rect.minY-display.frame.minY+40,width:rect.width,height:rect.height-41)
  let scale=min(2.0, 3840.0/rect.width, 2160.0/(rect.height-41))
  c.width=Int(rect.width*scale/2)*2;c.height=Int((rect.height-41)*scale/2)*2
  c.minimumFrameInterval=CMTime(value:1,timescale:60)
  let stream=SCStream(filter:filter,configuration:c,delegate:mon)
  self.stream=stream
  let settings=SCRecordingOutputConfiguration()
  settings.outputURL=URL(fileURLWithPath:args[2]);settings.outputFileType = .mp4
  let recorder=SCRecordingOutput(configuration:settings,delegate:mon)
  rec=recorder
  try stream.addRecordingOutput(recorder)
  try await stream.startCapture()
 }
 #endif
 func stop(){
  if ending {return};ending=true
  #if RECORD
  if let stream=stream {
   Task{ try? await stream.stopCapture();try? await Task.sleep(nanoseconds:3000000000);exit(6) }
  }; if recording {return}
  #endif
  panel.orderOut(nil);exit(0)
 }
}
MainActor.assumeIsolated {
if target=="--active" {
 let list=CGWindowListCopyWindowInfo([.optionOnScreenOnly,.excludeDesktopElements],0) as? [[String:Any]] ?? []
 for w in list where w["kCGWindowLayer"] as? Int==0 {
  guard let pid=w["kCGWindowOwnerPID"] as? Int32, NSRunningApplication(processIdentifier:pid)?.bundleIdentifier=="com.kingsoft.wpsoffice.mac",
        let r=CGRect(dictionaryRepresentation:w["kCGWindowBounds"] as! CFDictionary),r.width>550,r.height>280 else {continue}
  let title=(w["kCGWindowName"] as? String) ?? ""
  say("\(pid)")
  say(title);exit(0)
 }
 exit(2)
}
if target=="--check" {say("WebKit ready");exit(0)}
let app=NSApplication.shared
app.setActivationPolicy(.accessory)
let layer=Layer()
layer.start()
app.run()
}
