/**
 * macOS desktop-control helper for the experimental voice control (see
 * src/main/voice/voice-desktop.ts). One subcommand per invocation, JSON on
 * stdout, `{"error": "..."}` + exit 1 on failure. All coordinates are screen
 * points, origin top-left (the space CGEvent and the accessibility API share).
 *
 *   perms                                  accessibility / screen-recording status
 *   request-access accessibility|screenRecording   trigger the system consent prompt
 *   windows                                on-screen windows, front-most first
 *   window-at --x X --y Y                  the application whose window a click there lands in
 *   focus --pid N | --app NAME             bring an application forward
 *   open-app NAME                          launch (or activate) an application
 *   screenshot --out PATH [--window front|screen|ID] [--max-width N] [--region X0,Y0,X1,Y1]
 *                                          --region: that screen-point rectangle at full resolution (zoom)
 *   record --out PATH.mp4 [--window front|screen|ID] [--fps N] [--max-seconds N] [--stop-on-stdin-close]
 *                                          runs until SIGINT/SIGTERM, stdin EOF or the cap; JSON at the end
 *   ax-tree [--pid N] [--max N] [--find TEXT]   numbered accessibility elements of the front window
 *   ax-text [--pid N] [--offset N] [--limit N]  the window's text top to bottom, scrolled-out parts included
 *   click --x X --y Y [--button left|right|middle] [--clicks 1|2|3] [--modifiers shift,cmd,alt,ctrl]
 *   move --x X --y Y                       hover
 *   drag --from-x X --from-y Y --to-x X --to-y Y [--modifiers ...] [--steps N]
 *   press --pid N --role ROLE --x X --y Y --w W --h H [--title T] [--action AXPress]
 *                                          perform an accessibility action on the element ax-tree listed
 *   set-value --pid N --role ROLE --x X --y Y --w W --h H [--title T] --text STRING
 *                                          set a field's value through accessibility (no keystrokes)
 *   caret-end --pid N (element as for set-value)   put the caret after the element's last character
 *   rename --pid N (element as for set-value) --text STRING [--append] [--enter]
 *                                          Finder: open the name of a listed file for editing, write it, Enter keeps it
 *   type --text STRING
 *   key --combo "cmd+shift+s"
 *   scroll --dx DX --dy DY [--x X --y Y]
 *   window-frame --pid N [--win-id ID] [--x X --y Y] [--w W --h H]   move or resize a window
 *   menu --pid N [--path "File > Export…"]  list the menu bar / a menu, or press the item at the path
 *   dialog --pid N [--button TEXT]           list the front sheet/dialog (text + buttons), or press a button
 *   watch-input                            one JSON line per burst of the user's own mouse or keyboard input
 *                                          (this helper's events are left out); runs until stdin closes
 *
 *   click / move / drag / type / key / scroll accept --target-pid N: the events are
 *   posted to that process instead of the HID tap, so the app need not be in
 *   front and the user keeps the pointer (background delivery).
 *
 * Build: swiftc -O desktop-sidecar.swift -o desktop-sidecar
 */
import AVFoundation
import AppKit
import ApplicationServices
import CoreGraphics
import Foundation
import ImageIO
import ScreenCaptureKit
import UniformTypeIdentifiers

// MARK: - plumbing

struct Fail: Error {
    let message: String
    init(_ message: String) { self.message = message }
}

func emit(_ object: Any) {
    let data = try! JSONSerialization.data(withJSONObject: object, options: [.sortedKeys])
    FileHandle.standardOutput.write(data)
    FileHandle.standardOutput.write("\n".data(using: .utf8)!)
}

func die(_ message: String, code: Int32 = 1) -> Never {
    emit(["error": message])
    exit(code)
}

struct Args {
    let command: String
    let positionals: [String]
    let flags: [String: String]

    init(_ argv: [String]) {
        command = argv.count > 1 ? argv[1] : ""
        var positionals: [String] = []
        var flags: [String: String] = [:]
        var i = 2
        while i < argv.count {
            let a = argv[i]
            if a.hasPrefix("--") {
                let key = String(a.dropFirst(2))
                // typed text may itself begin with "--"
                if i + 1 < argv.count, key == "text" || !argv[i + 1].hasPrefix("--") {
                    flags[key] = argv[i + 1]
                    i += 2
                } else {
                    flags[key] = "true"
                    i += 1
                }
            } else {
                positionals.append(a)
                i += 1
            }
        }
        self.positionals = positionals
        self.flags = flags
    }

    func string(_ key: String) -> String? { flags[key] }
    func double(_ key: String) -> Double? { flags[key].flatMap(Double.init) }
    func int(_ key: String) -> Int? { flags[key].flatMap(Int.init) }
    func bool(_ key: String) -> Bool { flags[key] == "true" }
}

func rectDict(_ r: CGRect) -> [String: Any] {
    ["x": Int(r.origin.x.rounded()), "y": Int(r.origin.y.rounded()),
     "w": Int(r.size.width.rounded()), "h": Int(r.size.height.rounded())]
}

func sleepMs(_ ms: Int) { usleep(useconds_t(ms * 1000)) }

// MARK: - permissions

func perms() -> [String: Any] {
    ["accessibility": AXIsProcessTrusted(), "screenRecording": CGPreflightScreenCaptureAccess()]
}

/// Asking is what makes TCC list the app under the pane at all; a preflight
/// alone never creates the row, so a fresh install has nothing to tick.
func requestAccessCommand(_ args: Args) throws -> [String: Any] {
    switch args.positionals.first {
    case "accessibility":
        let opts = [kAXTrustedCheckOptionPrompt.takeUnretainedValue() as String: true] as CFDictionary
        return ["pane": "accessibility", "granted": AXIsProcessTrustedWithOptions(opts)]
    case "screenRecording":
        return ["pane": "screenRecording", "granted": CGRequestScreenCaptureAccess()]
    default:
        throw Fail("usage: request-access accessibility|screenRecording")
    }
}

func requireAccessibility() throws {
    if !AXIsProcessTrusted() {
        throw Fail("accessibility permission missing: allow this app under System Settings > Privacy & Security > Accessibility")
    }
    // behind the lock screen every application answers with an empty shell
    if let session = CGSessionCopyCurrentDictionary() as? [String: Any], (session["CGSSessionScreenIsLocked"] as? Int) == 1 {
        throw Fail("the screen is locked")
    }
}

/// Chromium and Electron build their accessibility tree only once a client asks for it
func appElement(_ pid: pid_t) -> AXUIElement {
    let el = AXUIElementCreateApplication(pid)
    AXUIElementSetMessagingTimeout(el, 1.5)
    AXUIElementSetAttributeValue(el, "AXManualAccessibility" as CFString, kCFBooleanTrue)
    return el
}

// MARK: - windows

struct WindowInfo {
    let id: Int
    let pid: Int32
    let app: String
    let title: String
    let bounds: CGRect
}

/// `panels`: also the modal panel level, where a print panel run without a parent window sits
func onScreenWindows(panels: Bool = false) -> [WindowInfo] {
    let options: CGWindowListOption = [.optionOnScreenOnly, .excludeDesktopElements]
    guard let list = CGWindowListCopyWindowInfo(options, kCGNullWindowID) as? [[String: Any]] else { return [] }
    var out: [WindowInfo] = []
    for w in list {
        guard let layer = w[kCGWindowLayer as String] as? Int,
              layer == 0 || panels && layer == Int(CGWindowLevelForKey(.modalPanelWindow)),
              let id = w[kCGWindowNumber as String] as? Int,
              let pid = w[kCGWindowOwnerPID as String] as? Int32,
              let boundsDict = w[kCGWindowBounds as String] as? NSDictionary,
              let bounds = CGRect(dictionaryRepresentation: boundsDict),
              bounds.width >= 40, bounds.height >= 40 else { continue }
        let alpha = (w[kCGWindowAlpha as String] as? Double) ?? 1
        if alpha < 0.05 { continue }
        out.append(WindowInfo(
            id: id, pid: pid,
            app: (w[kCGWindowOwnerName as String] as? String) ?? "",
            title: (w[kCGWindowName as String] as? String) ?? "",
            bounds: bounds))
    }
    // CGWindowList is front-to-back already; keep that order
    return out
}

func frontWindow() -> WindowInfo? {
    let frontPid = NSWorkspace.shared.frontmostApplication?.processIdentifier
    let windows = onScreenWindows()
    if let pid = frontPid, let w = windows.first(where: { $0.pid == pid }) { return w }
    return windows.first
}

func windowsCommand(_ args: Args) -> [String: Any] {
    let front = NSWorkspace.shared.frontmostApplication
    var plains: [pid_t: String] = [:]
    let rows: [[String: Any]] = onScreenWindows(panels: args.flags["panels"] != nil).map { w in
        let plain = plains[w.pid] ?? plainName(w.pid)
        plains[w.pid] = plain
        return ["id": w.id, "pid": Int(w.pid), "app": w.app, "plain": plain, "title": w.title,
                "bounds": rectDict(w.bounds), "front": front?.processIdentifier == w.pid]
    }
    return ["windows": rows, "frontApp": front?.localizedName ?? "", "frontPid": Int(front?.processIdentifier ?? 0),
            "frontPlain": front.map { plainName($0.processIdentifier) } ?? ""]
}

/// The window a click at this point lands in. Unlike `windows` this looks at every
/// layer (an always-on-top panel is what gets the click), except the screen-saver
/// level and above, where only click-through overlays live.
/// the application's name as its bundle is called, which the system language does not change
func plainName(_ pid: pid_t) -> String {
    NSRunningApplication(processIdentifier: pid)?.bundleURL?.deletingPathExtension().lastPathComponent ?? ""
}

func windowAtCommand(_ args: Args) throws -> [String: Any] {
    guard let x = args.double("x"), let y = args.double("y") else { throw Fail("--x and --y required (screen points)") }
    // the accessibility hit test skips windows that let the pointer through; the window list cannot tell
    var hit: AXUIElement?
    if AXUIElementCopyElementAtPosition(AXUIElementCreateSystemWide(), Float(x), Float(y), &hit) == .success, let el = hit {
        var pid: pid_t = 0
        if AXUIElementGetPid(el, &pid) == .success, pid > 0 {
            var row: [String: Any] = ["window": true, "pid": Int(pid), "app": NSRunningApplication(processIdentifier: pid)?.localizedName ?? "", "plain": plainName(pid)]
            // which window of the application: a sheet or a dialog is one of its own
            let role = axString(el, kAXRoleAttribute as String)
            var holder: CFTypeRef?
            let window = role == "AXWindow" || role == "AXSheet" ? el
                : AXUIElementCopyAttributeValue(el, kAXWindowAttribute as CFString, &holder) == .success ? (holder as! AXUIElement) : nil
            if let window = window, let frame = axFrame(window) { row["frame"] = rectDict(frame) }
            return row
        }
    }
    let point = CGPoint(x: x, y: y)
    let list = (CGWindowListCopyWindowInfo([.optionOnScreenOnly], kCGNullWindowID) as? [[String: Any]]) ?? []
    for w in list {
        guard let layer = w[kCGWindowLayer as String] as? Int, layer >= 0, layer < 1000,
              let pid = w[kCGWindowOwnerPID as String] as? Int32,
              let boundsDict = w[kCGWindowBounds as String] as? NSDictionary,
              let bounds = CGRect(dictionaryRepresentation: boundsDict), bounds.contains(point),
              ((w[kCGWindowAlpha as String] as? Double) ?? 1) >= 0.05 else { continue }
        return ["window": true, "pid": Int(pid), "app": (w[kCGWindowOwnerName as String] as? String) ?? "", "plain": plainName(pid), "frame": rectDict(bounds)]
    }
    return ["window": false]
}

func focusCommand(_ args: Args) throws -> [String: Any] {
    var app: NSRunningApplication?
    if let pid = args.int("pid") {
        app = NSRunningApplication(processIdentifier: pid_t(pid))
    } else if let name = args.string("app") ?? args.positionals.first {
        let lower = name.lowercased()
        app = NSWorkspace.shared.runningApplications.first {
            $0.localizedName?.lowercased() == lower || $0.bundleIdentifier?.lowercased() == lower
        } ?? NSWorkspace.shared.runningApplications.first {
            ($0.localizedName?.lowercased() ?? "").contains(lower)
        }
    }
    guard let target = app else { throw Fail("no running application matches; use `windows` to list them or `open-app` to launch one") }
    target.activate(options: [])
    sleepMs(300)
    return ["ok": true, "app": target.localizedName ?? "", "pid": Int(target.processIdentifier)]
}

func openAppCommand(_ args: Args) throws -> [String: Any] {
    guard let name = args.string("app") ?? args.positionals.first, !name.isEmpty else { throw Fail("application name required") }
    func open(_ arguments: [String]) throws -> String? {
        let proc = Process()
        proc.executableURL = URL(fileURLWithPath: "/usr/bin/open")
        proc.arguments = arguments
        let err = Pipe()
        proc.standardError = err
        try proc.run()
        proc.waitUntilExit()
        if proc.terminationStatus == 0 { return nil }
        let msg = String(data: err.fileHandleForReading.readDataToEndOfFile(), encoding: .utf8) ?? ""
        return msg.trimmingCharacters(in: .whitespacesAndNewlines)
    }
    var bundle: URL?
    if let failure = try open(["-a", name]) {
        // the name as said need not be the file's: iTerm2 is iTerm.app, and a localized name is in no file name
        guard let found = try installedApp(named: name) else { throw Fail("open failed: \(failure)") }
        if let again = try open([found.path]) { throw Fail("open failed: \(again)") }
        bundle = found
    }
    // give the app a moment to register, then report the pid
    var app: NSRunningApplication?
    let lower = name.lowercased()
    for _ in 0..<20 {
        sleepMs(250)
        let running = NSWorkspace.shared.runningApplications
        app = bundle.flatMap { url in running.first { $0.bundleURL?.standardizedFileURL == url.standardizedFileURL } }
            ?? running.first { ($0.localizedName?.lowercased() ?? "") == lower || ($0.bundleIdentifier?.lowercased() ?? "") == lower }
            ?? running.first { ($0.localizedName?.lowercased() ?? "").contains(lower) }
        if app != nil { break }
    }
    return ["ok": true, "app": app?.localizedName ?? name, "pid": Int(app?.processIdentifier ?? 0)]
}

/// An installed application known by this name: its own names first, then its names in other languages.
/// Two applications answering to the name at the deciding level is a failure, not a guess.
func installedApp(named name: String) throws -> URL? {
    let want = name.lowercased()
    let home = FileManager.default.homeDirectoryForCurrentUser.path
    var apps: [URL] = []
    for dir in ["/Applications", "/Applications/Utilities", "/System/Applications", "/System/Applications/Utilities", home + "/Applications"] {
        let entries = (try? FileManager.default.contentsOfDirectory(at: URL(fileURLWithPath: dir), includingPropertiesForKeys: nil)) ?? []
        apps += entries.filter { $0.pathExtension == "app" }
    }
    func strings(_ url: URL) -> [String] {
        guard let data = try? Data(contentsOf: url),
              let plist = try? PropertyListSerialization.propertyList(from: data, format: nil) as? [String: Any] else { return [] }
        var out: [String] = []
        for key in ["CFBundleDisplayName", "CFBundleName"] {
            if let text = plist[key] as? String { out.append(text) }
        }
        // a .loctable holds one such dictionary per language
        for case let table as [String: Any] in plist.values {
            for key in ["CFBundleDisplayName", "CFBundleName"] {
                if let text = table[key] as? String { out.append(text) }
            }
        }
        return out
    }
    let own = apps.filter { app in
        let info = Bundle(url: app)?.infoDictionary ?? [:]
        let names = [app.deletingPathExtension().lastPathComponent]
            + ["CFBundleName", "CFBundleDisplayName", "CFBundleExecutable", "CFBundleIdentifier"].compactMap { info[$0] as? String }
        return names.contains { $0.lowercased() == want }
    }
    if own.count == 1 { return own[0] }
    if own.count > 1 { throw Fail("more than one application is called \"\(name)\"") }
    let localized = apps.filter { app in
        let resources = app.appendingPathComponent("Contents/Resources")
        var files = [resources.appendingPathComponent("InfoPlist.loctable")]
        for lproj in (try? FileManager.default.contentsOfDirectory(at: resources, includingPropertiesForKeys: nil)) ?? [] where lproj.pathExtension == "lproj" {
            files.append(lproj.appendingPathComponent("InfoPlist.strings"))
        }
        return files.contains { strings($0).contains { $0.lowercased() == want } }
    }
    if localized.count > 1 { throw Fail("more than one application is called \"\(name)\"") }
    return localized.first
}

// MARK: - screenshot

func writePNG(_ image: CGImage, to path: String) throws {
    let url = URL(fileURLWithPath: path)
    try FileManager.default.createDirectory(at: url.deletingLastPathComponent(), withIntermediateDirectories: true)
    guard let dest = CGImageDestinationCreateWithURL(url as CFURL, UTType.png.identifier as CFString, 1, nil) else {
        throw Fail("cannot create PNG at \(path)")
    }
    CGImageDestinationAddImage(dest, image, nil)
    if !CGImageDestinationFinalize(dest) { throw Fail("cannot write PNG at \(path)") }
}

func downscale(_ image: CGImage, maxWidth: Int) -> CGImage {
    guard maxWidth > 0, image.width > maxWidth else { return image }
    let scale = Double(maxWidth) / Double(image.width)
    let w = maxWidth, h = max(1, Int((Double(image.height) * scale).rounded()))
    guard let ctx = CGContext(data: nil, width: w, height: h, bitsPerComponent: 8, bytesPerRow: 0,
                              space: CGColorSpaceCreateDeviceRGB(),
                              bitmapInfo: CGImageAlphaInfo.premultipliedLast.rawValue) else { return image }
    ctx.interpolationQuality = .high
    ctx.draw(image, in: CGRect(x: 0, y: 0, width: w, height: h))
    return ctx.makeImage() ?? image
}

final class CaptureOutcome: @unchecked Sendable {
    var result: Result<CGImage, Error> = .failure(Fail("capture did not finish"))
}

/// In-process capture. A spawned `screencapture` came back fully transparent
/// under the packaged app even though this process passes the Screen Recording
/// preflight; ScreenCaptureKit is checked against this process directly.
@available(macOS 14.0, *)
func captureViaScreenCaptureKit(windowId: Int?, displayId: CGDirectDisplayID) throws -> CGImage {
    let done = DispatchSemaphore(value: 0)
    let outcome = CaptureOutcome()
    Task {
        defer { done.signal() }
        do {
            let content = try await SCShareableContent.excludingDesktopWindows(false, onScreenWindowsOnly: false)
            let filter: SCContentFilter
            if let id = windowId {
                guard let w = content.windows.first(where: { Int($0.windowID) == id }) else {
                    throw Fail("window \(id) is not capturable; run `windows` again")
                }
                filter = SCContentFilter(desktopIndependentWindow: w)
            } else {
                guard let d = content.displays.first(where: { $0.displayID == displayId }) ?? content.displays.first else {
                    throw Fail("no display to capture")
                }
                filter = SCContentFilter(display: d, excludingWindows: [])
            }
            let config = SCStreamConfiguration()
            let scale = CGFloat(filter.pointPixelScale)
            config.width = max(1, Int(filter.contentRect.width * scale))
            config.height = max(1, Int(filter.contentRect.height * scale))
            config.showsCursor = true
            config.captureResolution = .best
            config.ignoreShadowsSingleWindow = true
            outcome.result = .success(try await SCScreenshotManager.captureImage(contentFilter: filter, configuration: config))
        } catch {
            outcome.result = .failure(error)
        }
    }
    done.wait()
    return try outcome.result.get()
}

/// every pixel alpha 0: the capture was silently denied, never a real frame
func isTransparent(_ image: CGImage) -> Bool {
    let w = 16, h = 16
    var px = [UInt8](repeating: 0, count: w * h * 4)
    let ok = px.withUnsafeMutableBytes { buf -> Bool in
        guard let ctx = CGContext(data: buf.baseAddress, width: w, height: h, bitsPerComponent: 8, bytesPerRow: w * 4,
                                  space: CGColorSpaceCreateDeviceRGB(),
                                  bitmapInfo: CGImageAlphaInfo.premultipliedLast.rawValue) else { return false }
        ctx.draw(image, in: CGRect(x: 0, y: 0, width: w, height: h))
        return true
    }
    guard ok else { return false }
    return stride(from: 3, to: px.count, by: 4).allSatisfy { px[$0] == 0 }
}

/// the display under a point, for `screen` shots of windows on a second monitor
func displayContaining(_ point: CGPoint) -> CGDirectDisplayID {
    var count: UInt32 = 0
    CGGetActiveDisplayList(0, nil, &count)
    var ids = [CGDirectDisplayID](repeating: 0, count: Int(count))
    CGGetActiveDisplayList(count, &ids, &count)
    return ids.first { CGDisplayBounds($0).contains(point) } ?? CGMainDisplayID()
}

/// pre-macOS 14 fallback: `screencapture` honours the calling app's grant.
func captureViaScreencapture(windowId: Int?) throws -> CGImage {
    let tmp = FileManager.default.temporaryDirectory
        .appendingPathComponent("genoffice-shot-\(getpid())-\(Int(Date().timeIntervalSince1970 * 1000)).png")
    let proc = Process()
    proc.executableURL = URL(fileURLWithPath: "/usr/sbin/screencapture")
    var argv = ["-x", "-o", "-t", "png"]
    if let id = windowId { argv += ["-l", String(id)] }
    argv.append(tmp.path)
    proc.arguments = argv
    let err = Pipe()
    proc.standardError = err
    try proc.run()
    proc.waitUntilExit()
    defer { try? FileManager.default.removeItem(at: tmp) }
    guard proc.terminationStatus == 0,
          let source = CGImageSourceCreateWithURL(tmp as CFURL, nil),
          let image = CGImageSourceCreateImageAtIndex(source, 0, nil) else {
        let msg = String(data: err.fileHandleForReading.readDataToEndOfFile(), encoding: .utf8) ?? ""
        throw Fail("screencapture failed: \(msg.trimmingCharacters(in: .whitespacesAndNewlines))")
    }
    return image
}

func screenshotCommand(_ args: Args) throws -> [String: Any] {
    guard let out = args.string("out"), !out.isEmpty else { throw Fail("--out PATH required") }
    if !CGPreflightScreenCaptureAccess() {
        throw Fail("screen recording permission missing: allow this app under System Settings > Privacy & Security > Screen Recording")
    }
    let which = args.string("window") ?? "front"
    let maxWidth = args.int("max-width") ?? 1280
    var bounds: CGRect
    var window: WindowInfo?
    var displayId = CGMainDisplayID()
    var region: CGRect?
    if let spec = args.string("region") {
        let parts = spec.split(separator: ",").compactMap { Double($0.trimmingCharacters(in: .whitespaces)) }
        guard parts.count == 4, parts[2] > parts[0], parts[3] > parts[1] else {
            throw Fail("--region wants X0,Y0,X1,Y1 in screen points with X1 > X0 and Y1 > Y0")
        }
        region = CGRect(x: parts[0], y: parts[1], width: parts[2] - parts[0], height: parts[3] - parts[1])
    }
    if let r = region {
        displayId = displayContaining(CGPoint(x: r.midX, y: r.midY))
        bounds = CGDisplayBounds(displayId)
    } else if which == "screen" {
        if let front = frontWindow() {
            displayId = displayContaining(CGPoint(x: front.bounds.midX, y: front.bounds.midY))
        }
        bounds = CGDisplayBounds(displayId)
    } else {
        if which == "front" {
            window = frontWindow()
        } else if let id = Int(which) {
            window = onScreenWindows().first { $0.id == id }
        }
        guard let w = window else { throw Fail("no window matches \(which); run `windows` first") }
        bounds = w.bounds
    }
    let raw: CGImage
    if #available(macOS 14.0, *) {
        raw = try captureViaScreenCaptureKit(windowId: window?.id, displayId: displayId)
    } else {
        raw = try captureViaScreencapture(windowId: window?.id)
    }
    guard raw.width > 1, !isTransparent(raw) else {
        throw Fail("capture returned no pixels although Screen Recording reads as granted; toggle this app off and on under System Settings > Privacy & Security > Screen Recording, then restart it")
    }
    var cropped = raw
    if let r = region {
        // the display capture is in pixels; the region is in points of that display
        let scale = Double(raw.width) / bounds.width
        let clipped = r.intersection(bounds)
        guard clipped.width >= 1, clipped.height >= 1 else { throw Fail("--region lies outside the display") }
        let px = CGRect(x: (clipped.minX - bounds.minX) * scale, y: (clipped.minY - bounds.minY) * scale,
                        width: clipped.width * scale, height: clipped.height * scale).integral
        guard let c = raw.cropping(to: px) else { throw Fail("could not crop the region") }
        cropped = c
        bounds = clipped
    }
    let final = downscale(cropped, maxWidth: maxWidth)
    try writePNG(final, to: out)
    var result: [String: Any] = [
        "path": out,
        "pixelWidth": final.width, "pixelHeight": final.height,
        // one screenshot pixel = this many screen points (map click coordinates with it)
        "pointsPerPixel": bounds.width / Double(final.width),
        "bounds": rectDict(bounds),
    ]
    if let w = window {
        result["window"] = ["id": w.id, "pid": Int(w.pid), "app": w.app, "title": w.title]
    }
    if region != nil { result["region"] = true }
    return result
}

// MARK: - screen recording

/// Continuous capture for demo videos: SCStream frames appended straight into
/// an H.264 .mp4. One long-lived invocation; the host stops it by closing
/// stdin (`--stop-on-stdin-close`) or with SIGINT/SIGTERM, `--max-seconds`
/// bounds a forgotten recording. ScreenCaptureKit does not re-deliver static
/// frames, so a quiet screen yields a sparse (still valid) timeline. Everything
/// after the sync argument checks runs on the concurrency executor; the main
/// thread only runs the run loop, since SCStream callbacks may land there.
var traceEnabled = false
/// keeps the recorder alive for the whole process: a local would be released
/// right after its last use, taking the stream and the stop timers with it
var liveRecorder: AnyObject?
func trace(_ s: String) {
    if traceEnabled { FileHandle.standardError.write("[record] \(s)\n".data(using: .utf8)!) }
}

@available(macOS 14.0, *)
final class Recorder: NSObject, SCStreamOutput, SCStreamDelegate {
    let out: String
    let window: WindowInfo?
    let displayId: CGDirectDisplayID
    let fps: Int
    let maxSeconds: Int
    let stopOnStdinClose: Bool
    var stream: SCStream?
    var writer: AVAssetWriter?
    var input: AVAssetWriterInput?
    var width = 0
    var height = 0
    var frames = 0
    var firstPTS: CMTime?
    var lastPTS: CMTime?
    var failure: Error?
    var stopping = false
    var signalSources: [DispatchSourceSignal] = []
    let startedAt = Date()

    init(out: String, window: WindowInfo?, displayId: CGDirectDisplayID, fps: Int, maxSeconds: Int, stopOnStdinClose: Bool) {
        self.out = out
        self.window = window
        self.displayId = displayId
        self.fps = fps
        self.maxSeconds = maxSeconds
        self.stopOnStdinClose = stopOnStdinClose
    }

    func start() async throws {
        trace("content lookup")
        let content = try await SCShareableContent.excludingDesktopWindows(false, onScreenWindowsOnly: false)
        trace("content ok: \(content.windows.count) windows")
        let filter: SCContentFilter
        if let w = window {
            guard let scw = content.windows.first(where: { Int($0.windowID) == w.id }) else {
                throw Fail("window \(w.id) is not capturable; run `windows` again")
            }
            filter = SCContentFilter(desktopIndependentWindow: scw)
        } else {
            guard let d = content.displays.first(where: { $0.displayID == displayId }) ?? content.displays.first else {
                throw Fail("no display to capture")
            }
            filter = SCContentFilter(display: d, excludingWindows: [])
        }
        let scale = CGFloat(filter.pointPixelScale)
        // H.264 wants even dimensions
        width = max(2, Int(filter.contentRect.width * scale) & ~1)
        height = max(2, Int(filter.contentRect.height * scale) & ~1)
        let config = SCStreamConfiguration()
        config.width = width
        config.height = height
        config.showsCursor = true
        config.pixelFormat = kCVPixelFormatType_32BGRA
        config.minimumFrameInterval = CMTime(value: 1, timescale: CMTimeScale(fps))
        config.queueDepth = 6
        config.captureResolution = .best
        config.ignoreShadowsSingleWindow = true

        let url = URL(fileURLWithPath: out)
        try? FileManager.default.removeItem(at: url)
        let writer = try AVAssetWriter(outputURL: url, fileType: .mp4)
        let input = AVAssetWriterInput(mediaType: .video, outputSettings: [
            AVVideoCodecKey: AVVideoCodecType.h264,
            AVVideoWidthKey: width,
            AVVideoHeightKey: height,
            AVVideoCompressionPropertiesKey: [
                AVVideoAverageBitRateKey: max(2_000_000, width * height * 3),
                AVVideoExpectedSourceFrameRateKey: fps,
                AVVideoMaxKeyFrameIntervalKey: fps * 2,
                AVVideoProfileLevelKey: AVVideoProfileLevelH264HighAutoLevel,
            ],
        ])
        input.expectsMediaDataInRealTime = true
        guard writer.canAdd(input) else { throw Fail("asset writer rejected the video track") }
        writer.add(input)
        self.writer = writer
        self.input = input

        let stream = SCStream(filter: filter, configuration: config, delegate: self)
        try stream.addStreamOutput(self, type: .screen, sampleHandlerQueue: DispatchQueue(label: "genoffice.record"))
        trace("startCapture")
        try await stream.startCapture()
        trace("capturing")
        self.stream = stream

        var started: [String: Any] = ["started": true, "path": out, "pixelWidth": width, "pixelHeight": height, "fps": fps, "maxSeconds": maxSeconds]
        if let w = window { started["window"] = ["id": w.id, "app": w.app, "title": w.title] }
        emit(started)
        armStopChannels()
        trace("stop channels armed")
    }

    /// signals, stdin EOF (opt-in: a /dev/null stdin would stop at once), the cap
    func armStopChannels() {
        signal(SIGINT, SIG_IGN)
        signal(SIGTERM, SIG_IGN)
        for sig in [SIGINT, SIGTERM] {
            let src = DispatchSource.makeSignalSource(signal: sig, queue: .main)
            src.setEventHandler { [weak self] in self?.requestStop(nil) }
            src.resume()
            signalSources.append(src)
        }
        if stopOnStdinClose {
            DispatchQueue.global().async { [weak self] in
                _ = FileHandle.standardInput.readDataToEndOfFile()
                DispatchQueue.main.async { self?.requestStop(nil) }
            }
        }
        DispatchQueue.main.asyncAfter(deadline: .now() + .seconds(maxSeconds)) { [weak self] in self?.requestStop(nil) }
    }

    /// main queue only; the first caller wins
    func requestStop(_ streamError: Error?) {
        if stopping { return }
        stopping = true
        trace("stop requested (\(frames) frames)")
        Task { await self.finish(streamError) }
    }

    func finish(_ streamError: Error?) async {
        if let stream { try? await stream.stopCapture() }
        trace("capture stopped")
        let url = URL(fileURLWithPath: out)
        if let writer, let input, writer.status == .writing {
            input.markAsFinished()
            await writer.finishWriting()
        }
        trace("writer finished: \(writer?.status.rawValue ?? -1)")
        if let e = streamError ?? failure ?? (writer?.status == .failed ? writer?.error : nil) {
            try? FileManager.default.removeItem(at: url)
            die("recording failed: \(e.localizedDescription)")
        }
        if frames == 0 {
            try? FileManager.default.removeItem(at: url)
            die("recording captured no frames although Screen Recording reads as granted; toggle this app off and on under System Settings > Privacy & Security > Screen Recording, then restart it")
        }
        var durationMs = Int(Date().timeIntervalSince(startedAt) * 1000)
        if let a = firstPTS, let b = lastPTS {
            durationMs = Int(CMTimeGetSeconds(CMTimeSubtract(b, a)) * 1000)
        }
        var result: [String: Any] = [
            "path": out, "durationMs": durationMs, "frames": frames,
            "pixelWidth": width, "pixelHeight": height, "fps": fps,
        ]
        if let w = window {
            result["window"] = ["id": w.id, "pid": Int(w.pid), "app": w.app, "title": w.title]
        }
        emit(result)
        exit(0)
    }

    func stream(_ stream: SCStream, didOutputSampleBuffer sb: CMSampleBuffer, of type: SCStreamOutputType) {
        guard type == .screen, sb.isValid, CMSampleBufferGetImageBuffer(sb) != nil,
              let writer, let input else { return }
        guard let attachments = CMSampleBufferGetSampleAttachmentsArray(sb, createIfNecessary: false) as? [[SCStreamFrameInfo: Any]],
              let status = attachments.first?[.status] as? Int, status == SCFrameStatus.complete.rawValue else { return }
        let pts = CMSampleBufferGetPresentationTimeStamp(sb)
        if writer.status == .unknown {
            trace("first frame")
            guard writer.startWriting() else {
                failure = writer.error ?? Fail("asset writer refused to start")
                return
            }
            writer.startSession(atSourceTime: pts)
            firstPTS = pts
        }
        guard writer.status == .writing, input.isReadyForMoreMediaData else { return }
        if input.append(sb) {
            frames += 1
            lastPTS = pts
        } else if failure == nil {
            failure = writer.error ?? Fail("asset writer dropped a frame")
        }
    }

    func stream(_ stream: SCStream, didStopWithError error: Error) {
        DispatchQueue.main.async { self.requestStop(error) }
    }
}

@available(macOS 14.0, *)
func recordCommand(_ args: Args) throws -> Never {
    guard let out = args.string("out"), !out.isEmpty else { throw Fail("--out PATH required") }
    if !CGPreflightScreenCaptureAccess() {
        throw Fail("screen recording permission missing: allow this app under System Settings > Privacy & Security > Screen Recording")
    }
    traceEnabled = args.bool("debug")
    let which = args.string("window") ?? "front"
    var window: WindowInfo?
    var displayId = CGMainDisplayID()
    if which == "screen" {
        if let front = frontWindow() {
            displayId = displayContaining(CGPoint(x: front.bounds.midX, y: front.bounds.midY))
        }
    } else {
        window = which == "front" ? frontWindow() : Int(which).flatMap { id in onScreenWindows().first { $0.id == id } }
        guard window != nil else { throw Fail("no window matches \(which); run `windows` first") }
    }
    trace("args ok; window=\(window?.id ?? -1) display=\(displayId)")
    let recorder = Recorder(
        out: out, window: window, displayId: displayId,
        fps: min(max(args.int("fps") ?? 30, 1), 60),
        maxSeconds: min(max(args.int("max-seconds") ?? 120, 1), 600),
        stopOnStdinClose: args.bool("stop-on-stdin-close"))
    liveRecorder = recorder
    Task {
        do {
            try await recorder.start()
        } catch let e as Fail {
            die(e.message)
        } catch {
            die("could not start capture: \(error.localizedDescription)")
        }
    }
    dispatchMain()
}

// MARK: - accessibility tree

func axValue(_ el: AXUIElement, _ attr: String) -> AnyObject? {
    var value: AnyObject?
    let err = AXUIElementCopyAttributeValue(el, attr as CFString, &value)
    return err == .success ? value : nil
}

func axString(_ el: AXUIElement, _ attr: String) -> String? {
    guard let v = axValue(el, attr) else { return nil }
    if let s = v as? String { return s }
    if let n = v as? NSNumber { return n.stringValue }
    if let u = v as? URL { return u.absoluteString }
    return nil
}

@_silgen_name("_AXUIElementGetWindow")
func _AXUIElementGetWindow(_ element: AXUIElement, _ id: UnsafeMutablePointer<CGWindowID>) -> AXError

/// A window's own id: what tells it from another window of the application with the same frame or title.
func axWindowId(_ el: AXUIElement) -> Int? {
    var id: CGWindowID = 0
    return _AXUIElementGetWindow(el, &id) == .success && id != 0 ? Int(id) : nil
}

func axFrame(_ el: AXUIElement) -> CGRect? {
    guard let p = axValue(el, kAXPositionAttribute as String), let s = axValue(el, kAXSizeAttribute as String) else { return nil }
    var point = CGPoint.zero, size = CGSize.zero
    guard AXValueGetValue(p as! AXValue, .cgPoint, &point), AXValueGetValue(s as! AXValue, .cgSize, &size) else { return nil }
    return CGRect(origin: point, size: size)
}

func axChildren(_ el: AXUIElement) -> [AXUIElement] {
    (axValue(el, kAXChildrenAttribute as String) as? [AXUIElement]) ?? []
}

/// The children worth walking: of a list or a table only what is in view. A save panel lists a
/// whole folder, and each of those elements costs several calls to say it is out of view.
func axShownChildren(_ el: AXUIElement, _ role: String) -> [AXUIElement] {
    if role == "AXList", let shown = axValue(el, "AXVisibleChildren") as? [AXUIElement], !shown.isEmpty { return shown }
    if role == "AXOutline" || role == "AXTable", let rows = axValue(el, "AXVisibleRows") as? [AXUIElement], !rows.isEmpty {
        // a header and whatever else is not a row stay
        return axChildren(el).filter { axString($0, kAXRoleAttribute as String) != "AXRow" } + rows
    }
    return axChildren(el)
}

let interactiveRoles: Set<String> = [
    "AXButton", "AXPopUpButton", "AXMenuButton", "AXCheckBox", "AXRadioButton", "AXTextField",
    "AXTextArea", "AXSecureTextField", "AXComboBox", "AXSlider", "AXLink", "AXMenuItem",
    "AXMenuBarItem", "AXTab", "AXDisclosureTriangle", "AXIncrementor", "AXColorWell",
    "AXSearchField", "AXCell", "AXRow", "AXSwitch", "AXToggle",
]
let containerSkip: Set<String> = ["AXScrollBar", "AXSplitter", "AXGrowArea"]
let clippingRoles: Set<String> = ["AXScrollArea", "AXWebArea"]
/// drawn outside the window that owns them
let unclippedRoles: Set<String> = ["AXMenu", "AXMenuBar", "AXMenuItem", "AXPopover", "AXSheet", "AXDrawer"]
let wrapperRoles: Set<String> = ["AXGroup", "AXGenericElement", "AXScrollArea", "AXLayoutArea", "AXSplitGroup", "AXUnknown"]

func axBool(_ el: AXUIElement, _ attr: String) -> Bool {
    (axValue(el, attr) as? Bool) ?? false
}

/// the text an element is known by: title, description, value, placeholder
func axLabelParts(_ el: AXUIElement) -> (title: String, desc: String, value: String, placeholder: String) {
    (axString(el, kAXTitleAttribute as String) ?? "",
     axString(el, kAXDescriptionAttribute as String) ?? "",
     axString(el, kAXRoleAttribute as String) == "AXSecureTextField" ? "" : (axString(el, kAXValueAttribute as String) ?? ""),
     axString(el, kAXPlaceholderValueAttribute as String) ?? "")
}

/// developer-assigned identity (AppKit identifier, or the DOM id in web views): survives layout changes
func axIdentifier(_ el: AXUIElement) -> String? {
    for attr in [kAXIdentifierAttribute as String, "AXDOMIdentifier"] {
        if let s = axString(el, attr), !s.isEmpty { return s }
    }
    return nil
}

/// The field Finder edits a file's name in: a window of its own without a title, its parent the application.
func renameEditor(_ appEl: AXUIElement) -> AXUIElement? {
    guard let focused = axValue(appEl, kAXFocusedUIElementAttribute as String) else { return nil }
    let el = focused as! AXUIElement
    guard axString(el, kAXRoleAttribute as String) == "AXTextField", let parent = axValue(el, kAXParentAttribute as String),
          axString(parent as! AXUIElement, kAXRoleAttribute as String) == "AXApplication" else { return nil }
    return el
}

/// The folder window the edited name lies in; none for a name on the desktop.
func renameFolder(_ appEl: AXUIElement, _ editor: AXUIElement) -> AXUIElement? {
    guard let at = axFrame(editor) else { return nil }
    return ((axValue(appEl, kAXWindowsAttribute as String) as? [AXUIElement]) ?? []).first {
        axString($0, kAXSubroleAttribute as String) == "AXStandardWindow"
            && axFrame($0)?.contains(CGPoint(x: at.midX, y: at.midY)) == true
    }
}

func axTreeCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    let first = try axTreeOnce(args)
    let hasText = ((first["elements"] as? [[String: Any]]) ?? []).contains { ($0["role"] as? String) == "AXStaticText" }
    if hasText || args.string("find") != nil { return first }
    // a web view asked for its tree a moment ago is still building it
    sleepMs(400)
    return try axTreeOnce(args)
}

/// The text of the front window from top to bottom, scrolled-out parts included: what a page says, without its controls.
func axTextCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    var pid: pid_t
    if let p = args.int("pid") { pid = pid_t(p) }
    else if let front = NSWorkspace.shared.frontmostApplication { pid = front.processIdentifier }
    else { throw Fail("no front-most application") }
    let appEl = appElement(pid)
    var root: AXUIElement? = axValue(appEl, kAXFocusedWindowAttribute as String).map { $0 as! AXUIElement }
    if root == nil { root = (axValue(appEl, kAXWindowsAttribute as String) as? [AXUIElement])?.first }
    guard let windowEl = root else { throw Fail("the application exposes no accessible window") }
    let deadline = Date().addingTimeInterval(8)
    // a page is its web areas; a window without one is read whole
    var webAreas: [AXUIElement] = []
    var search: [(AXUIElement, Int)] = [(windowEl, 0)]
    var at = 0
    while at < search.count, at < 3000, webAreas.isEmpty || at < 600, Date() < deadline {
        let (el, depth) = search[at]
        at += 1
        if axString(el, kAXRoleAttribute as String) == "AXWebArea" { webAreas.append(el); continue }
        if depth < 12 { for child in axChildren(el) { search.append((child, depth + 1)) } }
    }
    var lines: [String] = []
    var lastBottom = -CGFloat.infinity
    var visited = 0
    var cut = false
    func walk(_ el: AXUIElement, _ depth: Int) {
        if visited >= 40000 || depth > 60 || Date() >= deadline { cut = true; return }
        visited += 1
        let role = axString(el, kAXRoleAttribute as String) ?? ""
        if role == "AXSecureTextField" || containerSkip.contains(role) || unclippedRoles.contains(role) { return }
        if role == "AXStaticText" || role == "AXHeading" && axChildren(el).isEmpty {
            let text = (axString(el, kAXValueAttribute as String) ?? axString(el, kAXTitleAttribute as String) ?? "")
                .trimmingCharacters(in: .whitespacesAndNewlines)
            if text.isEmpty { return }
            let frame = axFrame(el) ?? .zero
            // pieces of one line (text, a link, more text) read as one paragraph
            if frame.minY < lastBottom + 2, !lines.isEmpty { lines[lines.count - 1] += " " + text }
            else { lines.append(text) }
            lastBottom = frame.maxY
            return
        }
        if role == "AXHeading" { lastBottom = -CGFloat.infinity }
        // an editor keeps its text as the value of the text area; its children are only the links and pictures in it
        if role == "AXTextArea" || role == "AXTextField" {
            let text = (axString(el, kAXValueAttribute as String) ?? "").trimmingCharacters(in: .whitespacesAndNewlines)
            if !text.isEmpty { lines.append(text); lastBottom = -CGFloat.infinity; return }
        }
        for child in axChildren(el) { walk(child, depth + 1) }
        if role == "AXHeading" || role == "AXRow" { lastBottom = -CGFloat.infinity }
    }
    for rootEl in webAreas.isEmpty ? [windowEl] : webAreas { walk(rootEl, 0) }
    let whole = lines.joined(separator: "\n")
    let offset = max(0, args.int("offset") ?? 0), limit = max(1, args.int("limit") ?? 6000)
    // counted the way the caller counts its limits, in UTF-16 units; a pair split by a page end stays with the earlier page
    let chars = Array(whole.utf16)
    var from = min(offset, chars.count), to = min(chars.count, offset + limit)
    if from < chars.count, UTF16.isTrailSurrogate(chars[from]) { from += 1 }
    if to < chars.count, to > from, UTF16.isTrailSurrogate(chars[to]) { to += 1 }
    let piece = String(decoding: chars[from..<max(from, to)], as: UTF16.self)
    return [
        "app": NSRunningApplication(processIdentifier: pid)?.localizedName ?? "", "pid": Int(pid),
        "window": ["title": axString(windowEl, kAXTitleAttribute as String) ?? ""],
        "text": piece, "offset": offset, "total": chars.count, "cut": cut,
    ]
}

func axTreeOnce(_ args: Args) throws -> [String: Any] {
    let maxCount = args.int("max") ?? 300
    let find = args.string("find")?.lowercased()
    var pid: pid_t
    if let p = args.int("pid") { pid = pid_t(p) }
    else if let front = NSWorkspace.shared.frontmostApplication { pid = front.processIdentifier }
    else { throw Fail("no front-most application") }
    let appEl = appElement(pid)
    let appName = NSRunningApplication(processIdentifier: pid)?.localizedName ?? ""
    var root: AXUIElement? = axValue(appEl, kAXFocusedWindowAttribute as String).map { $0 as! AXUIElement }
    let editor = plainName(pid) == "Finder" ? renameEditor(appEl) : nil
    // the name being edited is the focused window then, and the folder it is in is behind it
    if let editor { root = renameFolder(appEl, editor) ?? editor }
    if root == nil { root = (axValue(appEl, kAXWindowsAttribute as String) as? [AXUIElement])?.first }
    guard let windowEl = root else {
        throw Fail("application \(appName) exposes no accessible window (self-drawn UI?); fall back to screenshot coordinates")
    }
    let windowTitle = axString(windowEl, kAXTitleAttribute as String) ?? ""
    let windowFrame = axFrame(windowEl) ?? .zero

    var elements: [[String: Any]] = []
    // a plain read lists what is on the screen: a subtree scrolled out of its window, scroll area or page is not walked
    var queue: [(AXUIElement, Int, CGRect, Int)] = [(windowEl, 0, find == nil && windowFrame.width >= 1 ? windowFrame : .infinite, -1)]
    // rows without a name met on the way down: a search lists the row of a text it finds, the one thing there that can be pressed
    var rows: [(el: AXUIElement, frame: CGRect, listed: Bool)] = []
    // Electron/web views repeat one control at several depths; one row per (role, frame, label)
    var seen = Set<String>()
    func list(_ el: AXUIElement, _ role: String, _ f: CGRect, _ depth: Int) {
        let (title, desc, value, placeholder) = axLabelParts(el)
        let label = !title.isEmpty ? title : (!desc.isEmpty ? desc : (!value.isEmpty ? value : placeholder))
        let interactive = interactiveRoles.contains(role)
        if !interactive && label.isEmpty { return }
        let key = "\(role)|\(Int(f.minX)),\(Int(f.minY)),\(Int(f.width)),\(Int(f.height))|\(label)"
        guard seen.insert(key).inserted else { return }
        var row: [String: Any] = [
            "id": elements.count + 1, "role": role, "bounds": rectDict(f), "interactive": interactive, "depth": depth,
        ]
        if !title.isEmpty { row["title"] = title }
        if !desc.isEmpty { row["description"] = desc }
        if !value.isEmpty { row["value"] = String(value.prefix(200)) }
        if !placeholder.isEmpty { row["placeholder"] = placeholder }
        if let ident = axIdentifier(el) { row["identifier"] = ident }
        if let enabled = axValue(el, kAXEnabledAttribute as String) as? Bool, !enabled { row["disabled"] = true }
        if axBool(el, kAXFocusedAttribute as String) { row["focused"] = true }
        if axBool(el, kAXSelectedAttribute as String) { row["selected"] = true }
        if let sub = axString(el, kAXSubroleAttribute as String), !sub.isEmpty { row["subrole"] = sub }
        elements.append(row)
    }
    if find == nil, let el = editor, let f = axFrame(el) { list(el, "AXTextField", f, 0) }
    let deadline = Date().addingTimeInterval(4)
    var visited = 0
    // a text search walks the whole window (web views nest deep) and reports matches only
    let visitCap = find == nil ? 6000 : 25000
    let depthCap = find == nil ? 14 : 40
    var scanned = 0
    var head = 0
    while head < queue.count, elements.count < maxCount, visited < visitCap, Date() < deadline {
        let (el, depth, clip, inRow) = queue[head]
        head += 1
        visited += 1
        let role = axString(el, kAXRoleAttribute as String) ?? ""
        if containerSkip.contains(role) { continue }
        let frame = axFrame(el)
        var childClip = unclippedRoles.contains(role) ? CGRect.infinite : clip
        if let f = frame, f.width >= 1, f.height >= 1, !childClip.isInfinite {
            if !f.intersects(childClip) { continue }
            if clippingRoles.contains(role) { childClip = childClip.intersection(f) }
        }
        let (title, desc, value, placeholder) = axLabelParts(el)
        let interactive = interactiveRoles.contains(role)
        let readable = role == "AXStaticText" || role == "AXHeading" || role == "AXImage"
        let label = !title.isEmpty ? title : (!desc.isEmpty ? desc : (!value.isEmpty ? value : placeholder))
        if let f = frame, f.width >= 1, f.height >= 1, el != windowEl, interactive || (readable && !label.isEmpty) {
            scanned += 1
            let haystack = [title, desc, value, placeholder].joined(separator: "\n").lowercased()
            if find == nil || haystack.contains(find!) {
                // the row of a text a search finds goes along with everything it says, as a plain read would list it:
                // the caller names the row from that, one way for both kinds of read
                if find != nil, role == "AXStaticText", inRow >= 0, !rows[inRow].listed {
                    rows[inRow].listed = true
                    list(rows[inRow].el, "AXRow", rows[inRow].frame, depth)
                    var stack = axChildren(rows[inRow].el)
                    var looked = 0
                    while let inner = stack.popLast(), looked < 200 {
                        looked += 1
                        if axString(inner, kAXRoleAttribute as String) == "AXStaticText", let innerFrame = axFrame(inner),
                           innerFrame.width >= 1, innerFrame.height >= 1 {
                            list(inner, "AXStaticText", innerFrame, depth)
                        }
                        stack.append(contentsOf: axChildren(inner).reversed())
                    }
                }
                list(el, role, f, depth)
            }
        }
        // unnamed layout wrappers (web <div>s, AXGroup nesting) don't spend depth budget
        let wrapper = wrapperRoles.contains(role) && label.isEmpty
        let childDepth = wrapper ? depth : depth + 1
        if childDepth <= depthCap {
            var childRow = inRow
            if role == "AXRow" {
                // a text belongs to the row nearest above it, and a named row speaks for itself
                childRow = -1
                if label.isEmpty, let f = frame, f.width >= 1, f.height >= 1 {
                    rows.append((el, f, false))
                    childRow = rows.count - 1
                }
            }
            // a search reaches what is scrolled out too
            let children = find == nil ? axShownChildren(el, role) : axChildren(el)
            for child in children { queue.append((child, childDepth, childClip, childRow)) }
        }
    }
    var result: [String: Any] = [
        "app": appName, "plain": plainName(pid), "pid": Int(pid),
        "window": ["title": windowTitle, "bounds": rectDict(windowFrame), "id": axWindowId(windowEl) ?? 0],
        "elements": elements, "truncated": head < queue.count,
    ]
    if let f = find { result["find"] = f; result["scanned"] = scanned }
    return result
}

// MARK: - accessibility actions

/// Re-locate an element ax-tree listed in the live tree. Ids are per call, so the
/// handle is identity (AXIdentifier / DOM id) when the app assigns one, else role +
/// title + frame. Several equally good candidates mean the row is ambiguous now
/// (a list re-rendered, a dialog opened): refuse rather than act on a guess.
func findElement(pid: pid_t, role: String, frame: CGRect, title: String?, identifier: String?, windowId: Int? = nil) throws -> AXUIElement {
    let appEl = appElement(pid)
    // a name being edited is in no window of the list below: it was listed with the folder it lies in
    if role == "AXTextField", plainName(pid) == "Finder", let editor = renameEditor(appEl), let f = axFrame(editor),
       abs(f.minX - frame.minX) <= 2, abs(f.minY - frame.minY) <= 2,
       abs(f.width - frame.width) <= 2, abs(f.height - frame.height) <= 2,
       identifier == nil || axIdentifier(editor) == identifier,
       (windowId ?? 0) == 0 || axWindowId(renameFolder(appEl, editor) ?? editor) == windowId { return editor }
    var roots: [AXUIElement] = []
    if let focused = axValue(appEl, kAXFocusedWindowAttribute as String) { roots.append(focused as! AXUIElement) }
    for w in (axValue(appEl, kAXWindowsAttribute as String) as? [AXUIElement]) ?? [] where !roots.contains(w) { roots.append(w) }
    if let want = windowId, want != 0 {
        // a sheet has an id of its own and is listed only while it has the focus: it stays reachable under its window, or under another sheet
        var at = 0
        while at < roots.count, at < 64 {
            let under = ((axValue(roots[at], "AXSheets") as? [AXUIElement]) ?? [])
                + axChildren(roots[at]).filter { axString($0, kAXRoleAttribute as String) == "AXSheet" }
            for sheet in under where !roots.contains(sheet) { roots.append(sheet) }
            at += 1
        }
        // only the window the control was listed in: another window's long list would use the allowance up, and its lookalikes are not this control
        roots = roots.filter { axWindowId($0) == want }
        if roots.isEmpty { throw Fail("gone: the window this was listed in is closed; run ax-tree again") }
    }
    let wantTitle = (title ?? "").isEmpty ? nil : title
    let sameFrame = { (f: CGRect) -> Bool in
        abs(f.minX - frame.minX) <= 2 && abs(f.minY - frame.minY) <= 2 && abs(f.width - frame.width) <= 2 && abs(f.height - frame.height) <= 2
    }
    // what is in view first: walking every entry of a large folder takes longer than the caller waits
    // one allowance for both passes, well under what the caller waits: a rename still has its own steps to take
    let deadline = Date().addingTimeInterval(12)
    let shownDeadline = Date().addingTimeInterval(4)
    var shown = roots.map { ($0, 0, CGRect.infinite) }
    var at = 0
    var here: [AXUIElement] = []
    while at < shown.count, at < 6000, Date() < shownDeadline {
        let (el, depth, clip) = shown[at]
        at += 1
        let itsRole = axString(el, kAXRoleAttribute as String) ?? ""
        let itsFrame = axFrame(el)
        var childClip = unclippedRoles.contains(itsRole) ? CGRect.infinite : clip
        if let f = itsFrame, f.width >= 1, f.height >= 1 {
            if !childClip.isInfinite, !f.intersects(childClip) { continue }
            if depth == 0 || clippingRoles.contains(itsRole) { childClip = childClip.isInfinite ? f : childClip.intersection(f) }
        }
        if itsRole == role, let f = itsFrame, sameFrame(f),
           wantTitle == nil || axString(el, kAXTitleAttribute as String) == wantTitle,
           identifier == nil || axIdentifier(el) == identifier { here.append(el) }
        if depth < 40 { for child in axShownChildren(el, itsRole) { shown.append((child, depth + 1, childClip)) } }
    }
    if here.count == 1 { return here[0] }
    var byIdentity: [AXUIElement] = []
    var byTitleFrame: [AXUIElement] = []
    var byFrame: [AXUIElement] = []
    var queue: [(AXUIElement, Int)] = roots.map { ($0, 0) }
    var visited = 0
    while !queue.isEmpty, visited < 25000 {
        // half a walk cannot tell one match from several
        guard Date() < deadline else {
            throw Fail("gone: \(role) at \(Int(frame.minX)),\(Int(frame.minY)) was not found in time; run ax-tree again")
        }
        let (el, depth) = queue.removeFirst()
        visited += 1
        if axString(el, kAXRoleAttribute as String) == role {
            let t = axString(el, kAXTitleAttribute as String) ?? ""
            if let want = identifier, axIdentifier(el) == want, wantTitle == nil || t == wantTitle! {
                byIdentity.append(el)
            } else if let f = axFrame(el), sameFrame(f) {
                if wantTitle == nil || t == wantTitle! { byTitleFrame.append(el) } else { byFrame.append(el) }
            }
        }
        if depth < 40 { for child in axChildren(el) { queue.append((child, depth + 1)) } }
    }
    let where_ = "\(role)\(wantTitle.map { " \"\($0)\"" } ?? "") at \(Int(frame.minX)),\(Int(frame.minY))"
    // several windows of one application carry the same identifiers: the frame tells them apart
    if byIdentity.count > 1 {
        let here = byIdentity.filter { axFrame($0).map(sameFrame) ?? false }
        if !here.isEmpty { byIdentity = here }
    }
    for candidates in [byIdentity, byTitleFrame] {
        if candidates.count == 1 { return candidates[0] }
        if candidates.count > 1 {
            // identical duplicates (a control mirrored at several depths of a web view) are the same thing
            let frames = Set(candidates.compactMap { axFrame($0) }.map { "\(Int($0.minX)),\(Int($0.minY)),\(Int($0.width)),\(Int($0.height))" })
            if frames.count == 1 { return candidates[0] }
            throw Fail("ambiguous: \(candidates.count) elements now match \(where_); run ax-tree again and pick by the new list")
        }
    }
    // same place, different title: content changed under us (a renamed tab, a re-sorted list)
    if let el = byFrame.first, byFrame.count == 1 {
        let now = axString(el, kAXTitleAttribute as String) ?? ""
        throw Fail("stale: \(where_) is now titled \"\(now)\"; run ax-tree again")
    }
    throw Fail("gone: \(where_) is no longer in the window; run ax-tree again")
}

func elementArgs(_ args: Args) throws -> (pid_t, AXUIElement) {
    guard let pid = args.int("pid") else { throw Fail("--pid required") }
    guard let role = args.string("role"), let x = args.double("x"), let y = args.double("y"),
          let w = args.double("w"), let h = args.double("h") else {
        throw Fail("--role, --x, --y, --w, --h required (the element's ax-tree row)")
    }
    let el = try findElement(pid: pid_t(pid), role: role, frame: CGRect(x: x, y: y, width: w, height: h),
                             title: args.string("title"), identifier: args.string("identifier"),
                             windowId: args.int("win-id"))
    return (pid_t(pid), el)
}

func pressCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    let (_, el) = try elementArgs(args)
    let action = args.string("action") ?? (kAXPressAction as String)
    var names: CFArray?
    let supported = AXUIElementCopyActionNames(el, &names) == .success ? ((names as? [String]) ?? []) : []
    // a row of a list or sidebar is chosen, not pressed
    if !supported.contains(action), axString(el, kAXRoleAttribute as String) == "AXRow" {
        var settable: DarwinBoolean = false
        if AXUIElementIsAttributeSettable(el, kAXSelectedAttribute as CFString, &settable) == .success, settable.boolValue,
           AXUIElementSetAttributeValue(el, kAXSelectedAttribute as CFString, kCFBooleanTrue) == .success {
            sleepMs(120)
            return ["ok": true, "action": "select", "delivered": axBool(el, kAXSelectedAttribute as String) ? "verified" : "unverified"]
        }
    }
    guard supported.contains(action) else {
        throw Fail("element does not support \(action) (has: \(supported.joined(separator: ", "))); click its coordinates instead")
    }
    // a toggle's value flip is the one state change a press reliably leaves behind
    let before = axString(el, kAXValueAttribute as String)
    let err = AXUIElementPerformAction(el, action as CFString)
    guard err == .success else { throw Fail("\(action) failed (AXError \(err.rawValue)); not delivered") }
    sleepMs(120)
    let after = axString(el, kAXValueAttribute as String)
    let verified = before != nil && after != nil && before != after
    return ["ok": true, "action": action, "delivered": verified ? "verified" : "unverified"]
}

func setValueCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    let (_, el) = try elementArgs(args)
    guard let text = args.string("text") else { throw Fail("--text required") }
    var settable: DarwinBoolean = false
    AXUIElementIsAttributeSettable(el, kAXValueAttribute as CFString, &settable)
    // a slider or a stepper holds a number and refuses a string
    if axValue(el, kAXValueAttribute as String) is NSNumber {
        guard let number = Double(text) else { throw Fail("this control holds a number: give one") }
        let read = { (axValue(el, kAXValueAttribute as String) as? NSNumber)?.doubleValue }
        let low = (axValue(el, kAXMinValueAttribute as String) as? NSNumber)?.doubleValue
        let high = (axValue(el, kAXMaxValueAttribute as String) as? NSNumber)?.doubleValue
        if let low = low, let high = high, number < low || number > high {
            throw Fail("this control goes from \(low) to \(high): give a number on that scale")
        }
        if settable.boolValue, AXUIElementSetAttributeValue(el, kAXValueAttribute as CFString, NSNumber(value: number)) == .success {
            sleepMs(80)
        } else {
            // one that cannot be written is stepped, as its arrow keys would, until the next step would pass the number
            var actions: CFArray?
            AXUIElementCopyActionNames(el, &actions)
            let names = (actions as? [String]) ?? []
            guard names.contains(kAXIncrementAction as String), names.contains(kAXDecrementAction as String), var now = read() else {
                throw Fail("this control cannot be set through accessibility: drag it instead")
            }
            for _ in 0..<200 {
                let up = number > now
                guard AXUIElementPerformAction(el, (up ? kAXIncrementAction : kAXDecrementAction) as CFString) == .success else { break }
                sleepMs(20)
                guard let next = read(), next != now else { break }
                if up ? next >= number : next <= number {
                    // the nearer of the two sides of the number
                    if abs(next - number) > abs(now - number) {
                        _ = AXUIElementPerformAction(el, (up ? kAXDecrementAction : kAXIncrementAction) as CFString)
                        sleepMs(20)
                    }
                    break
                }
                now = next
            }
        }
        var reply: [String: Any] = ["ok": true, "value": read().map { String($0) } ?? ""]
        if let low = low, let high = high { reply["range"] = "\(low) to \(high)" }
        return reply
    }
    guard settable.boolValue else { throw Fail("element's value is not settable through accessibility; click it and use type") }
    AXUIElementSetAttributeValue(el, kAXFocusedAttribute as CFString, kCFBooleanTrue)
    let err = AXUIElementSetAttributeValue(el, kAXValueAttribute as CFString, text as CFString)
    guard err == .success else { throw Fail("set value failed (AXError \(err.rawValue)); click it and use type") }
    sleepMs(80)
    let now = axString(el, kAXValueAttribute as String) ?? ""
    return ["ok": true, "value": String(now.prefix(200)), "verified": now == text]
}

/// Puts the caret after the last character of a text element, so what is typed next is added to it.
func caretEndCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    let (_, el) = try elementArgs(args)
    let length = (axValue(el, kAXNumberOfCharactersAttribute as String) as? NSNumber)?.intValue
        ?? (axString(el, kAXValueAttribute as String) ?? "").utf16.count
    var range = CFRange(location: length, length: 0)
    guard let value = AXValueCreate(.cfRange, &range),
          AXUIElementSetAttributeValue(el, kAXSelectedTextRangeAttribute as CFString, value) == .success else {
        throw Fail("the caret of this element cannot be placed through accessibility")
    }
    sleepMs(40)
    return ["ok": true, "at": length]
}

/// A search, a dialog or a sheet: the fields of Finder that hold text rather than a file's name.
func finderTakesText(_ appEl: AXUIElement, _ el: AXUIElement) -> Bool {
    if axString(el, kAXSubroleAttribute as String) == "AXSearchField" { return true }
    let dialog = frontDialog(appEl)
    var at = el
    for _ in 0..<40 {
        if ["AXToolbar", "AXSheet"].contains(axString(at, kAXRoleAttribute as String) ?? "") { return true }
        if let dialog, CFEqual(at, dialog) { return true }
        guard let up = axValue(at, kAXParentAttribute as String) else { return false }
        at = up as! AXUIElement
    }
    return false
}

/// Writing the listed name changes what Finder shows, not the file: the name has to be opened first, as Return does.
func renameCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    let (pid, el) = try elementArgs(args)
    guard let text = args.string("text"), !text.isEmpty else { throw Fail("--text required") }
    let appEl = appElement(pid)
    try applyTargetPid(args)
    let wasOpen = renameEditor(appEl)
    if let open = wasOpen {
        guard CFEqual(open, el) else {
            throw Fail("a name is already open for editing in Finder: press return to keep it or escape to drop it, then read the window again")
        }
    } else {
        var row = el
        for _ in 0..<4 where axString(row, kAXRoleAttribute as String) != "AXRow" {
            guard let up = axValue(row, kAXParentAttribute as String) else { break }
            row = up as! AXUIElement
        }
        guard axString(row, kAXRoleAttribute as String) == "AXRow",
              let above = axValue(row, kAXParentAttribute as String) else {
            // any other field may be a file's name (columns, Get Info): written to, it would only look renamed
            guard finderTakesText(appEl, el) else {
                throw Fail("not renamed: here select the file, press return, read the window again and type into the name that is open")
            }
            return ["ok": true, "name": false]
        }
        let list = above as! AXUIElement
        // Return goes to the folder window in front, which need not be the one this file is in
        if let window = axValue(row, kAXWindowAttribute as String) {
            AXUIElementPerformAction(window as! AXUIElement, kAXRaiseAction as CFString)
            sleepMs(150)
        }
        AXUIElementSetAttributeValue(list, kAXFocusedAttribute as CFString, kCFBooleanTrue)
        AXUIElementSetAttributeValue(list, kAXSelectedRowsAttribute as CFString, [row] as CFArray)
        sleepMs(150)
        guard let chosen = axValue(list, kAXSelectedRowsAttribute as String) as? [AXUIElement], chosen == [row],
              let focused = axValue(appEl, kAXFocusedUIElementAttribute as String), CFEqual(focused, list) else {
            throw Fail("the file could not be selected, so its name was left as it is")
        }
        _ = try keyCommand(Args(["", "key", "--combo", "return"]))
        for _ in 0..<20 where renameEditor(appEl) == nil { sleepMs(75) }
        if let open = renameEditor(appEl), let at = axFrame(open), let line = axFrame(row), !line.intersects(at) {
            _ = try keyCommand(Args(["", "key", "--combo", "escape"]))
            throw Fail("Finder opened the name of another file, so nothing was renamed")
        }
    }
    guard let editor = renameEditor(appEl) else { throw Fail("Finder did not open the name for editing, so it was left as it is") }
    let before = axString(editor, kAXValueAttribute as String) ?? ""
    let name = args.bool("append") ? before + text : text
    guard AXUIElementSetAttributeValue(editor, kAXValueAttribute as CFString, name as CFString) == .success,
          axString(editor, kAXValueAttribute as String) == name else {
        // what was typed into a name open before this call is not ours to drop: it is put back
        if wasOpen != nil, AXUIElementSetAttributeValue(editor, kAXValueAttribute as CFString, before as CFString) == .success,
           axString(editor, kAXValueAttribute as String) == before {
            throw Fail("the new name could not be written: the name is open for editing as it was")
        }
        // a name that reads otherwise than it was must not be kept by a later return
        _ = try keyCommand(Args(["", "key", "--combo", "escape"]))
        throw Fail("the new name could not be written, so the file keeps the name it had")
    }
    guard args.bool("enter") else { return ["ok": true, "name": true] }
    _ = try keyCommand(Args(["", "key", "--combo", "return"]))
    for _ in 0..<20 where renameEditor(appEl) != nil { sleepMs(75) }
    sleepMs(200)
    let dialog = frontDialog(appEl) != nil
    if !dialog, renameEditor(appEl) != nil {
        throw Fail("not renamed yet: the name is still open for editing after return")
    }
    return ["ok": true, "name": true, "dialog": dialog]
}

// MARK: - menus and dialogs

func axTitle(_ el: AXUIElement) -> String { axString(el, kAXTitleAttribute as String) ?? "" }

func menuEntry(_ el: AXUIElement) -> [String: Any] {
    var row: [String: Any] = ["title": axTitle(el)]
    if let enabled = axValue(el, kAXEnabledAttribute as String) as? Bool, !enabled { row["disabled"] = true }
    if let mark = axString(el, kAXMenuItemMarkCharAttribute as String), !mark.isEmpty { row["checked"] = true }
    if let key = axString(el, kAXMenuItemCmdCharAttribute as String), !key.isEmpty { row["shortcut"] = key }
    if axChildren(el).contains(where: { axString($0, kAXRoleAttribute as String) == "AXMenu" }) { row["submenu"] = true }
    return row
}

/// items of a menu bar item / menu item: its AXMenu child's children
func menuItems(_ el: AXUIElement) -> [AXUIElement] {
    for child in axChildren(el) where axString(child, kAXRoleAttribute as String) == "AXMenu" {
        return axChildren(child).filter { !axTitle($0).isEmpty || axChildren($0).isEmpty == false }
    }
    return []
}

func normalizedTitle(_ s: String) -> String {
    s.replacingOccurrences(of: "…", with: "").replacingOccurrences(of: "...", with: "").trimmingCharacters(in: .whitespaces).lowercased()
}

func menuCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    guard let pid = args.int("pid") else { throw Fail("--pid required (from windows / ax-tree)") }
    let appEl = appElement(pid_t(pid))
    guard let bar = axValue(appEl, kAXMenuBarAttribute as String) else {
        throw Fail("application exposes no menu bar")
    }
    let barEl = bar as! AXUIElement
    let path = (args.string("path") ?? args.positionals.first ?? "")
        .split(separator: ">").map { String($0).trimmingCharacters(in: .whitespaces) }.filter { !$0.isEmpty }
    var level = axChildren(barEl)
    var walked: [String] = []
    for (i, segment) in path.enumerated() {
        let want = normalizedTitle(segment)
        guard let hit = level.first(where: { normalizedTitle(axTitle($0)) == want })
            ?? level.first(where: { normalizedTitle(axTitle($0)).hasPrefix(want) }) else {
            throw Fail("no menu item \"\(segment)\" under \(walked.isEmpty ? "the menu bar" : walked.joined(separator: " > ")); items: \(level.map { axTitle($0) }.filter { !$0.isEmpty }.joined(separator: ", "))")
        }
        walked.append(axTitle(hit))
        let children = menuItems(hit)
        let last = i == path.count - 1
        if last {
            if children.isEmpty {
                if args.bool("resolve") { return ["would": walked.joined(separator: " > ")] }
                // pressing a disabled item succeeds and does nothing
                if let enabled = axValue(hit, kAXEnabledAttribute as String) as? Bool, !enabled {
                    throw Fail("\(walked.joined(separator: " > ")) is disabled now")
                }
                let err = AXUIElementPerformAction(hit, kAXPressAction as CFString)
                guard err == .success else { throw Fail("could not press \(walked.joined(separator: " > ")) (AXError \(err.rawValue))") }
                sleepMs(150)
                return ["ok": true, "pressed": walked.joined(separator: " > ")]
            }
            // a path ending on a menu lists it instead of pressing
            return ["path": walked.joined(separator: " > "), "items": children.map(menuEntry)]
        }
        guard !children.isEmpty else { throw Fail("\(walked.joined(separator: " > ")) has no submenu") }
        level = children
    }
    return ["path": "", "items": level.map(menuEntry)]
}

/// the dialog in front: a sheet on the focused window, or a window whose
/// subrole is a dialog / alert
/// a sheet is the focused "window" itself, or a child of the window it hangs from
func sheetOf(_ win: AXUIElement) -> AXUIElement? {
    if axString(win, kAXRoleAttribute as String) == "AXSheet" { return win }
    return axChildren(win).first { axString($0, kAXRoleAttribute as String) == "AXSheet" }
}

func frontDialog(_ appEl: AXUIElement) -> AXUIElement? {
    if let focused = axValue(appEl, kAXFocusedWindowAttribute as String) {
        let win = focused as! AXUIElement
        if let sheet = sheetOf(win) { return sheet }
        if let sheets = axValue(win, "AXSheets") as? [AXUIElement], let sheet = sheets.first { return sheet }
        let sub = axString(win, kAXSubroleAttribute as String) ?? ""
        let hasButton = axChildren(win).contains(where: { axString($0, kAXRoleAttribute as String) == "AXButton" })
        if sub == "AXDialog" || sub == "AXSystemDialog" || sub == "AXFloatingWindow" && hasButton { return win }
        // an open / save panel run as its own window is a standard window without title-bar buttons
        let titleBar = ["AXCloseButton", "AXMinimizeButton", "AXZoomButton"].contains { axValue(win, $0) != nil }
        if !titleBar && hasButton { return win }
    }
    for w in (axValue(appEl, kAXWindowsAttribute as String) as? [AXUIElement]) ?? [] {
        let sub = axString(w, kAXSubroleAttribute as String) ?? ""
        if let sheet = sheetOf(w) { return sheet }
        if sub == "AXDialog" || sub == "AXSystemDialog" { return w }
        if let sheets = axValue(w, "AXSheets") as? [AXUIElement], let sheet = sheets.first { return sheet }
    }
    return nil
}

func dialogCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    guard let pid = args.int("pid") else { throw Fail("--pid required (from windows / ax-tree)") }
    let appEl = appElement(pid_t(pid))
    guard let dialog = frontDialog(appEl) else { return ["dialog": false] }
    var texts: [String] = []
    var buttons: [(String, AXUIElement)] = []
    var fields: [[String: Any]] = []
    var queue: [(AXUIElement, Int)] = [(dialog, 0)]
    var visited = 0
    while !queue.isEmpty, visited < 3000 {
        let (el, depth) = queue.removeFirst()
        visited += 1
        let role = axString(el, kAXRoleAttribute as String) ?? ""
        switch role {
        case "AXButton", "AXDefaultButton":
            let t = axTitle(el).isEmpty ? (axString(el, kAXDescriptionAttribute as String) ?? "") : axTitle(el)
            if !t.isEmpty { buttons.append((t, el)) }
        case "AXStaticText", "AXHeading":
            let v = axString(el, kAXValueAttribute as String) ?? axTitle(el)
            if !v.isEmpty { texts.append(v) }
        case "AXTextField", "AXTextArea", "AXSecureTextField", "AXComboBox", "AXCheckBox", "AXRadioButton", "AXPopUpButton":
            var row: [String: Any] = ["role": role]
            if let f = axFrame(el) { row["bounds"] = rectDict(f) }
            let t = axTitle(el), v = role == "AXSecureTextField" ? "" : (axString(el, kAXValueAttribute as String) ?? ""), ph = axString(el, kAXPlaceholderValueAttribute as String) ?? ""
            if !t.isEmpty { row["title"] = t }
            if !v.isEmpty { row["value"] = String(v.prefix(120)) }
            if !ph.isEmpty { row["placeholder"] = ph }
            fields.append(row)
        default: break
        }
        if depth < 12 { for c in axShownChildren(el, role) { queue.append((c, depth + 1)) } }
    }
    if let want = args.string("button") ?? args.positionals.first, !want.isEmpty {
        let key = normalizedTitle(want)
        guard let (title, el) = buttons.first(where: { normalizedTitle($0.0) == key }) ?? buttons.first(where: { normalizedTitle($0.0).hasPrefix(key) }) else {
            throw Fail("dialog has no button \"\(want)\"; buttons: \(buttons.map { $0.0 }.joined(separator: ", "))")
        }
        if args.bool("resolve") { return ["would": title] }
        let err = AXUIElementPerformAction(el, kAXPressAction as CFString)
        guard err == .success else { throw Fail("could not press \"\(title)\" (AXError \(err.rawValue))") }
        sleepMs(150)
        return ["ok": true, "pressed": title]
    }
    var result: [String: Any] = [
        "dialog": true,
        "title": axTitle(dialog),
        "text": texts.joined(separator: "\n"),
        "buttons": buttons.map { $0.0 },
    ]
    if !fields.isEmpty { result["fields"] = fields }
    if let f = axFrame(dialog) { result["bounds"] = rectDict(f) }
    return result
}

// MARK: - input

/// set from --target-pid: events go to that process instead of the HID tap
var targetPid: pid_t?

/// marks every event this helper posts, so watch-input can tell them from the user's
let ownEventTag: Int64 = 0x47_4F_46_56

func post(_ event: CGEvent?) {
    event?.setIntegerValueField(.eventSourceUserData, value: ownEventTag)
    if let pid = targetPid { event?.postToPid(pid) } else { event?.post(tap: .cghidEventTap) }
}

func moveMouse(_ pt: CGPoint) {
    post(CGEvent(mouseEventSource: nil, mouseType: .mouseMoved, mouseCursorPosition: pt, mouseButton: .left))
    sleepMs(40)
}

func applyTargetPid(_ args: Args) throws {
    guard let raw = args.string("target-pid") else { return }
    guard let pid = Int32(raw), NSRunningApplication(processIdentifier: pid) != nil else {
        throw Fail("--target-pid \(raw) is not a running application")
    }
    targetPid = pid
}

func modifierFlags(_ spec: String?) throws -> CGEventFlags {
    var flags: CGEventFlags = []
    for part in (spec ?? "").lowercased().split(whereSeparator: { $0 == "," || $0 == "+" }).map(String.init) {
        switch part {
        case "cmd", "command", "meta": flags.insert(.maskCommand)
        case "shift": flags.insert(.maskShift)
        case "ctrl", "control": flags.insert(.maskControl)
        case "alt", "option", "opt": flags.insert(.maskAlternate)
        case "": break
        default: throw Fail("unknown modifier \"\(part)\"")
        }
    }
    return flags
}

func clickCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    guard let x = args.double("x"), let y = args.double("y") else { throw Fail("--x and --y required (screen points)") }
    let pt = CGPoint(x: x, y: y)
    let which = args.string("button") ?? "left"
    let (down, up, button): (CGEventType, CGEventType, CGMouseButton)
    switch which {
    case "right": (down, up, button) = (.rightMouseDown, .rightMouseUp, .right)
    case "middle": (down, up, button) = (.otherMouseDown, .otherMouseUp, .center)
    default: (down, up, button) = (.leftMouseDown, .leftMouseUp, .left)
    }
    let flags = try modifierFlags(args.string("modifiers"))
    moveMouse(pt)
    let clicks = max(1, min(3, args.int("clicks") ?? (args.bool("double") ? 2 : 1)))
    for n in 1...clicks {
        let d = CGEvent(mouseEventSource: nil, mouseType: down, mouseCursorPosition: pt, mouseButton: button)
        let u = CGEvent(mouseEventSource: nil, mouseType: up, mouseCursorPosition: pt, mouseButton: button)
        d?.setIntegerValueField(.mouseEventClickState, value: Int64(n))
        u?.setIntegerValueField(.mouseEventClickState, value: Int64(n))
        d?.flags = flags; u?.flags = flags
        post(d); sleepMs(30); post(u)
        if n < clicks { sleepMs(60) }
    }
    sleepMs(120)
    return ["ok": true, "x": Int(x.rounded()), "y": Int(y.rounded()), "button": which, "clicks": clicks]
}

func moveCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    guard let x = args.double("x"), let y = args.double("y") else { throw Fail("--x and --y required (screen points)") }
    moveMouse(CGPoint(x: x, y: y))
    sleepMs(200)
    return ["ok": true, "x": Int(x.rounded()), "y": Int(y.rounded())]
}

/// press, glide in steps (apps need intermediate drag events to start a drag), release
func dragCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    guard let fx = args.double("from-x"), let fy = args.double("from-y"),
          let tx = args.double("to-x"), let ty = args.double("to-y") else {
        throw Fail("--from-x --from-y --to-x --to-y required (screen points)")
    }
    let flags = try modifierFlags(args.string("modifiers"))
    let steps = max(2, min(60, args.int("steps") ?? 12))
    let from = CGPoint(x: fx, y: fy), to = CGPoint(x: tx, y: ty)
    moveMouse(from)
    let d = CGEvent(mouseEventSource: nil, mouseType: .leftMouseDown, mouseCursorPosition: from, mouseButton: .left)
    d?.flags = flags
    post(d); sleepMs(120)
    for i in 1...steps {
        let t = Double(i) / Double(steps)
        let pt = CGPoint(x: from.x + (to.x - from.x) * t, y: from.y + (to.y - from.y) * t)
        let m = CGEvent(mouseEventSource: nil, mouseType: .leftMouseDragged, mouseCursorPosition: pt, mouseButton: .left)
        m?.flags = flags
        post(m); sleepMs(16)
    }
    sleepMs(120)
    let u = CGEvent(mouseEventSource: nil, mouseType: .leftMouseUp, mouseCursorPosition: to, mouseButton: .left)
    u?.flags = flags
    post(u); sleepMs(150)
    return ["ok": true, "from": ["x": Int(fx.rounded()), "y": Int(fy.rounded())], "to": ["x": Int(tx.rounded()), "y": Int(ty.rounded())]]
}

func typeCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    guard let text = args.string("text") else { throw Fail("--text required") }
    let units = Array(text.utf16)
    // --each: a key event per character, for windows that read keys rather than text
    let step = args.bool("each") ? 1 : 16
    var i = 0
    while i < units.count {
        var end = min(i + step, units.count)
        if end < units.count, UTF16.isLeadSurrogate(units[end - 1]) { end += 1 }
        let chunk = Array(units[i..<end])
        let d = CGEvent(keyboardEventSource: nil, virtualKey: 0, keyDown: true)
        let u = CGEvent(keyboardEventSource: nil, virtualKey: 0, keyDown: false)
        chunk.withUnsafeBufferPointer { buf in
            d?.keyboardSetUnicodeString(stringLength: chunk.count, unicodeString: buf.baseAddress)
            u?.keyboardSetUnicodeString(stringLength: chunk.count, unicodeString: buf.baseAddress)
        }
        // a modifier of the shortcut pressed just before is still down in the system's view, and would turn text into shortcuts
        d?.flags = []
        u?.flags = []
        post(d); post(u)
        sleepMs(12)
        i = end
    }
    return ["ok": true, "characters": text.count]
}

let keyCodes: [String: CGKeyCode] = [
    "a": 0, "s": 1, "d": 2, "f": 3, "h": 4, "g": 5, "z": 6, "x": 7, "c": 8, "v": 9, "b": 11, "q": 12, "w": 13,
    "e": 14, "r": 15, "y": 16, "t": 17, "1": 18, "2": 19, "3": 20, "4": 21, "6": 22, "5": 23, "=": 24, "9": 25,
    "7": 26, "-": 27, "8": 28, "0": 29, "]": 30, "o": 31, "u": 32, "[": 33, "i": 34, "p": 35, "l": 37, "j": 38,
    "'": 39, "k": 40, ";": 41, "\\": 42, ",": 43, "/": 44, "n": 45, "m": 46, ".": 47, "`": 50,
    "return": 36, "enter": 36, "tab": 48, "space": 49, "delete": 51, "backspace": 51, "escape": 53, "esc": 53,
    "forwarddelete": 117, "home": 115, "end": 119, "pageup": 116, "pagedown": 121,
    "left": 123, "right": 124, "down": 125, "up": 126,
    "f1": 122, "f2": 120, "f3": 99, "f4": 118, "f5": 96, "f6": 97, "f7": 98, "f8": 100, "f9": 101, "f10": 109,
    "f11": 103, "f12": 111,
]

func keyCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    guard let combo = args.string("combo") ?? args.positionals.first, !combo.isEmpty else { throw Fail("--combo required, e.g. cmd+shift+s") }
    var flags: CGEventFlags = []
    var key: CGKeyCode?
    for part in combo.lowercased().split(separator: "+").map(String.init) {
        switch part {
        case "cmd", "command", "meta": flags.insert(.maskCommand)
        case "shift": flags.insert(.maskShift)
        case "ctrl", "control": flags.insert(.maskControl)
        case "alt", "option", "opt": flags.insert(.maskAlternate)
        case "fn": flags.insert(.maskSecondaryFn)
        default:
            guard let code = keyCodes[part] else { throw Fail("unknown key \"\(part)\"") }
            key = code
        }
    }
    guard let code = key else { throw Fail("combo needs a non-modifier key") }
    let d = CGEvent(keyboardEventSource: nil, virtualKey: code, keyDown: true)
    let u = CGEvent(keyboardEventSource: nil, virtualKey: code, keyDown: false)
    d?.flags = flags; u?.flags = flags
    post(d); sleepMs(30); post(u); sleepMs(80)
    return ["ok": true, "combo": combo]
}

func windowFrameCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    guard let pid = args.int("pid") else { throw Fail("--pid required") }
    let appEl = appElement(pid_t(pid))
    var windows: [AXUIElement] = []
    if let focused = axValue(appEl, kAXFocusedWindowAttribute as String) { windows.append(focused as! AXUIElement) }
    for w in (axValue(appEl, kAXWindowsAttribute as String) as? [AXUIElement]) ?? [] where !windows.contains(w) { windows.append(w) }
    let want = args.int("win-id") ?? 0
    guard let window = want != 0 ? windows.first(where: { axWindowId($0) == want }) : windows.first else {
        throw Fail("gone: that window is closed; run ax-tree again")
    }
    if let x = args.double("x"), let y = args.double("y") {
        var point = CGPoint(x: x, y: y)
        guard let value = AXValueCreate(.cgPoint, &point),
              AXUIElementSetAttributeValue(window, kAXPositionAttribute as CFString, value) == .success else { throw Fail("this window cannot be moved") }
    }
    if let w = args.double("w"), let h = args.double("h") {
        var size = CGSize(width: w, height: h)
        guard let value = AXValueCreate(.cgSize, &size),
              AXUIElementSetAttributeValue(window, kAXSizeAttribute as CFString, value) == .success else { throw Fail("this window cannot be resized") }
    }
    sleepMs(200)
    return ["ok": true, "bounds": rectDict(axFrame(window) ?? .zero)]
}

func scrollCommand(_ args: Args) throws -> [String: Any] {
    try requireAccessibility()
    let dx = Int32(args.double("dx") ?? 0), dy = Int32(args.double("dy") ?? 0)
    if let x = args.double("x"), let y = args.double("y") { moveMouse(CGPoint(x: x, y: y)) }
    // positive dy scrolls content down (wheel "towards the user")
    post(CGEvent(scrollWheelEvent2Source: nil, units: .pixel, wheelCount: 2, wheel1: -dy, wheel2: -dx, wheel3: 0))
    sleepMs(150)
    return ["ok": true, "dx": Int(dx), "dy": Int(dy)]
}

// MARK: - the user's own input

var lastInputLine = 0.0
var moveStart: (time: Double, at: CGPoint)?
/// a bumped trackpad is not the user taking over: the pointer has to travel this far within the window
let moveTravel = 12.0
let moveWindow = 0.25

func watchInputCommand() throws -> Never {
    try requireAccessibility()
    var mask: CGEventMask = 0
    let types: [CGEventType] = [
        .keyDown, .leftMouseDown, .rightMouseDown, .otherMouseDown, .scrollWheel,
        .mouseMoved, .leftMouseDragged, .rightMouseDragged, .otherMouseDragged,
    ]
    for type in types { mask |= CGEventMask(1) << CGEventMask(type.rawValue) }
    let callback: CGEventTapCallBack = { _, type, event, _ in
        if event.getIntegerValueField(.eventSourceUserData) == ownEventTag { return Unmanaged.passUnretained(event) }
        let now = ProcessInfo.processInfo.systemUptime
        var kind = type == .keyDown ? "key" : "mouse"
        if type == .mouseMoved {
            let at = event.location
            if let start = moveStart, now - start.time <= moveWindow {
                if hypot(at.x - start.at.x, at.y - start.at.y) < moveTravel { kind = "" }
            } else {
                moveStart = (now, at)
                kind = ""
            }
        }
        if !kind.isEmpty, now - lastInputLine >= 0.1 {
            lastInputLine = now
            emit(["input": kind])
        }
        return Unmanaged.passUnretained(event)
    }
    guard let tap = CGEvent.tapCreate(
        tap: .cgSessionEventTap, place: .headInsertEventTap, options: .listenOnly,
        eventsOfInterest: mask, callback: callback, userInfo: nil)
    else { throw Fail("the user's input cannot be watched: accessibility permission missing") }
    CFRunLoopAddSource(CFRunLoopGetMain(), CFMachPortCreateRunLoopSource(nil, tap, 0), .commonModes)
    CGEvent.tapEnable(tap: tap, enable: true)
    emit(["watching": true])
    // the parent closing stdin, or dying, ends the watch: no orphan is left behind
    DispatchQueue.global().async {
        while FileHandle.standardInput.availableData.count > 0 {}
        exit(0)
    }
    CFRunLoopRun()
    exit(0)
}

// MARK: - main

let args = Args(CommandLine.arguments)
do {
    try applyTargetPid(args)
    switch args.command {
    case "perms": emit(perms())
    case "request-access": emit(try requestAccessCommand(args))
    case "windows": emit(windowsCommand(args))
    case "window-at": emit(try windowAtCommand(args))
    case "focus": emit(try focusCommand(args))
    case "open-app": emit(try openAppCommand(args))
    case "screenshot": emit(try screenshotCommand(args))
    case "record":
        if #available(macOS 14.0, *) { try recordCommand(args) }
        die("record needs macOS 14 or newer")
    case "ax-tree": emit(try axTreeCommand(args))
    case "ax-text": emit(try axTextCommand(args))
    case "click": emit(try clickCommand(args))
    case "move": emit(try moveCommand(args))
    case "drag": emit(try dragCommand(args))
    case "press": emit(try pressCommand(args))
    case "set-value": emit(try setValueCommand(args))
    case "caret-end": emit(try caretEndCommand(args))
    case "rename": emit(try renameCommand(args))
    case "menu": emit(try menuCommand(args))
    case "dialog": emit(try dialogCommand(args))
    case "type": emit(try typeCommand(args))
    case "key": emit(try keyCommand(args))
    case "scroll": emit(try scrollCommand(args))
    case "window-frame": emit(try windowFrameCommand(args))
    case "watch-input": try watchInputCommand()
    default: die("unknown command \"\(args.command)\"", code: 2)
    }
} catch let e as Fail {
    die(e.message)
} catch {
    die("\(error)")
}
