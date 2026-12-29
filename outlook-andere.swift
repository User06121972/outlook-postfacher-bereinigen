// Nur lesen: zeigt Ordnerleiste und Nachrichten des gemeinsamen Posteingangs der Outlook-App.
// outlook-liste ordner | posteingang
import Cocoa
import ApplicationServices
setbuf(stdout, nil)
func a(_ e: AXUIElement, _ k: String) -> AnyObject? { var v: AnyObject?; return AXUIElementCopyAttributeValue(e, k as CFString, &v) == .success ? v : nil }
func s(_ e: AXUIElement, _ k: String) -> String { (a(e, k) as? String) ?? "" }
func kids(_ e: AXUIElement) -> [AXUIElement] { (a(e, "AXChildren") as? [AXUIElement]) ?? [] }
func set(_ e: AXUIElement, _ k: String, _ v: CFTypeRef) { AXUIElementSetAttributeValue(e, k as CFString, v) }
func fail(_ t: String) -> Never { print(t); exit(1) }
func find(_ e: AXUIElement, _ d: Int = 0, _ f: (AXUIElement) -> Bool) -> AXUIElement? {
  if f(e) { return e }; if d > 25 { return nil }
  for c in kids(e) { if let r = find(c, d + 1, f) { return r } }; return nil }

guard CommandLine.arguments.count == 2 else { fail("Aufruf: outlook-liste ordner | posteingang") }
let mode = CommandLine.arguments[1]
print("Bedienungshilfen erlaubt:", AXIsProcessTrusted())
guard let app = NSRunningApplication.runningApplications(withBundleIdentifier: "com.microsoft.Outlook").first else { fail("Outlook läuft nicht") }
let ax = AXUIElementCreateApplication(app.processIdentifier)
AXUIElementSetMessagingTimeout(ax, 5)
func openApp() { let p = Process(); p.launchPath = "/usr/bin/open"; p.arguments = ["-a", "Microsoft Outlook"]; p.launch(); p.waitUntilExit(); sleep(1) }
func win() -> AXUIElement {
  for i in 0..<20 { if i == 4 || i == 12 { openApp() }
    if let w = ((a(ax, "AXWindows") as? [AXUIElement]) ?? []).first(where: { s($0, "AXSubrole") == "AXStandardWindow" }) { return w }
    usleep(300_000) }
  fail("kein Fenster") }
openApp()
guard let o = find(win(), 0, { s($0, "AXRole") == "AXOutline" }) else { fail("keine Ordnerleiste") }
let side = ((a(o, "AXRows") as? [AXUIElement]) ?? []).map { r in (r, kids(r).first.map { s($0, "AXTitle") + " " + s($0, "AXDescription") + " " + s($0, "AXValue") } ?? "") }
if mode == "ordner" { for x in side { print("ORDNER", x.1, (a(x.0, "AXSelected") as? Bool) == true ? "[gewählt]" : "") }; exit(0) }

var alle = false, ok = false
for x in side.prefix(25) {
  if x.1.contains("Alle Konten") { alle = true }
  else if alle && x.1.contains("Posteingang") { set(x.0, "AXSelected", true as CFTypeRef); ok = true; sleep(3); break } }
if !ok { fail("gemeinsamer Posteingang nicht gefunden") }
func umschalter() -> AXUIElement? { find(win(), 0, { s($0, "AXRole") == "AXCheckBox" && s($0, "AXTitle").contains("Anderer Posteingang") }) }
guard let u = umschalter() else { fail("kein Umschalter") }
if s(u, "AXTitle").contains("Relevanz Ausgewählt") { AXUIElementPerformAction(u, "AXPress" as CFString); sleep(4) }
print("ANSICHT", umschalter().map { s($0, "AXTitle") } ?? "?")
guard let t = find(win(), 0, { s($0, "AXRole") == "AXTable" && s($0, "AXDescription") == "Nachrichtenliste" }) else { fail("keine Nachrichtenliste") }
let rows = (a(t, "AXRows") as? [AXUIElement]) ?? []
print("Zeilen:", rows.count)
for r in rows { let d = kids(r).first.map { s($0, "AXDescription") } ?? ""
  print("-", d.replacingOccurrences(of: "\\s+", with: " ", options: .regularExpression).prefix(330)) }
