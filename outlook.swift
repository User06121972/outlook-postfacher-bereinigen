// Bedient die neue Outlook-App auf dem Mac über die Bedienungshilfen.
// outlook suche <Absender> | links|abmelden|loesche <Absender> <Betreffanfang>
import Cocoa
import ApplicationServices
setbuf(stdout, nil)
func a(_ e: AXUIElement, _ k: String) -> AnyObject? { var v: AnyObject?; return AXUIElementCopyAttributeValue(e, k as CFString, &v) == .success ? v : nil }
func s(_ e: AXUIElement, _ k: String) -> String { (a(e, k) as? String) ?? "" }
func kids(_ e: AXUIElement) -> [AXUIElement] { (a(e, "AXChildren") as? [AXUIElement]) ?? [] }
func set(_ e: AXUIElement, _ k: String, _ v: CFTypeRef) { AXUIElementSetAttributeValue(e, k as CFString, v) }
func press(_ e: AXUIElement) -> Bool { AXUIElementPerformAction(e, "AXPress" as CFString) == .success }
func fail(_ t: String) -> Never { print(t); exit(1) }
func find(_ e: AXUIElement, _ d: Int = 0, _ f: (AXUIElement) -> Bool) -> AXUIElement? {
  if f(e) { return e }; if d > 25 { return nil }
  for c in kids(e) { if let r = find(c, d + 1, f) { return r } }; return nil }
func text(_ e: AXUIElement) -> String { ([s(e, "AXTitle"), s(e, "AXDescription"), s(e, "AXValue")] + kids(e).map(text)).filter { !$0.isEmpty }.joined(separator: " ") }

let A = CommandLine.arguments
let ORD = "Ordner: " + (CommandLine.arguments.count > 4 ? CommandLine.arguments[4] : "Posteingang")
if A.count < 3 || (A[1] != "suche" && A.count < 4) { fail("Aufruf: outlook suche <Absender> | links|abmelden|loesche <Absender> <Betreffanfang>") }
guard let app = NSRunningApplication.runningApplications(withBundleIdentifier: "com.microsoft.Outlook").first else { fail("Outlook läuft nicht") }
let ax = AXUIElementCreateApplication(app.processIdentifier)
AXUIElementSetMessagingTimeout(ax, 5)
func openApp() { let p = Process(); p.launchPath = "/usr/bin/open"; p.arguments = ["-a", "Microsoft Outlook"]; p.launch(); p.waitUntilExit(); sleep(1) }
func win() -> AXUIElement {
  for i in 0..<20 { if i == 4 || i == 12 { openApp() }
    if let w = ((a(ax, "AXWindows") as? [AXUIElement]) ?? []).first(where: { s($0, "AXSubrole") == "AXStandardWindow" }) { return w }
    usleep(300_000) }
  fail("kein Fenster") }
func isList(_ e: AXUIElement) -> Bool { s(e, "AXRole") == "AXTable" && s(e, "AXDescription") == "Nachrichtenliste" }
func list() -> AXUIElement? { find(win(), 0, isList) }
func rows() -> [(AXUIElement, String)] { guard let t = list() else { return [] }
  return ((a(t, "AXRows") as? [AXUIElement]) ?? []).map { ($0, (kids($0).first.map { s($0, "AXDescription") } ?? "").replacingOccurrences(of: "\\s+", with: " ", options: .regularExpression)) }.filter { $0.1.contains("Absender:") } }
func listFocus() -> Bool { guard let v = a(ax, "AXFocusedUIElement") else { return false }; return isList(v as! AXUIElement) }
func search(_ who: String) {
  // gemeinsamen Posteingang wählen, damit in allen Postfächern gesucht wird
  if let o = find(win(), 0, { s($0, "AXRole") == "AXOutline" }) { var alle = false
    for r in ((a(o, "AXRows") as? [AXUIElement]) ?? []).prefix(25) { let n = kids(r).first.map { s($0, "AXTitle") + s($0, "AXDescription") } ?? ""
      if n.contains("Alle Konten") { alle = true } else if alle && n.contains("Posteingang") { set(r, "AXSelected", true as CFTypeRef); sleep(2); break } } }
  func field() -> AXUIElement { find(win(), 0) { s($0, "AXRole") == "AXTextField" && s($0, "AXDescription") == "Suchen" } ?? { fail("kein Suchfeld") }() }
  set(field(), "AXFocused", true as CFTypeRef); usleep(400_000)
  set(field(), "AXValue", "Von:\"\(who)\"" as CFTypeRef); usleep(400_000)
  AXUIElementPerformAction(field(), "AXConfirm" as CFString); sleep(4)
  func scope() -> AXUIElement? { find(win(), 0) { s($0, "AXRole") == "AXPopUpButton" && s($0, "AXDescription") == "Suchbereich" } }
  if let q = scope(), s(q, "AXValue") != "Alle Postfächer" { _ = press(q); sleep(1)
    if let i = find(q, 0, { s($0, "AXRole") == "AXMenuItem" && s($0, "AXTitle") == "Alle Postfächer" }) ?? find(ax, 0, { s($0, "AXRole") == "AXMenuItem" && s($0, "AXTitle") == "Alle Postfächer" }) { _ = press(i); sleep(4) }
    else { print("Eintrag nicht gefunden:", text(q)); AXUIElementPerformAction(q, "AXCancel" as CFString) } }
  let b = scope().map { s($0, "AXValue") } ?? "?"
  if b != "Alle Postfächer" { fail("Suchbereich ist „\(b)“ statt „Alle Postfächer“ – abgebrochen") } }
func show() { let r = rows(); print("Treffer: \(r.count)"); for x in r { print(" -", x.1.replacingOccurrences(of: "\\s+", with: " ", options: .regularExpression).components(separatedBy: ", Nachrichtenvorschau")[0].components(separatedBy: " Nachrichtenvorschau")[0]) } }
func isSel(_ r: AXUIElement) -> Bool { (a(r, "AXSelected") as? Bool) == true }
func choose(_ inboxOnly: Bool) {
  let subj = "Betreff: " + A[3]
  func hits() -> [(AXUIElement, String)] { rows().filter { $0.1.contains(subj) && (!inboxOnly || $0.1.contains(ORD)) } }
  var h = hits(); for _ in 0..<5 where h.isEmpty { sleep(1); h = hits() }
  if h.isEmpty || (inboxOnly && h.count != 1) { fail("Treffer: \(h.count) – nichts getan") }
  for _ in 0..<4 { h = hits(); if h.isEmpty { sleep(1); continue }
    if let t = list() { set(t, "AXFocused", true as CFTypeRef); usleep(500_000) }
    set(h[0].0, "AXSelected", true as CFTypeRef); sleep(2)
    let sel = rows().filter { isSel($0.0) }
    if sel.count == 1, sel[0].1.contains(subj), !inboxOnly || sel[0].1.contains(ORD), listFocus(),
       NSWorkspace.shared.frontmostApplication?.bundleIdentifier == "com.microsoft.Outlook" { return } }
  fail("Auswahl unsicher – nichts getan") }

func dankeWeg() { if let n = kids(win()).first(where: { s($0, "AXRole") == "AXSheet" }), text(n).contains("Danke für die Meldung"), let b = find(n, 0, { s($0, "AXRole") == "AXButton" && s($0, "AXTitle") == "OK" }) { _ = press(b); sleep(1) } }
openApp(); app.activate(options: []); sleep(1); dankeWeg()
if let sh = kids(win()).first(where: { s($0, "AXRole") == "AXSheet" }), text(sh).contains("Junk-E-Mail melden"), let b = find(sh, 0, { s($0, "AXRole") == "AXButton" && s($0, "AXTitle") == "Abbrechen" }) { _ = press(b); print("offenen Dialog abgebrochen"); sleep(1) }
if A[1] == "junkloesche" {
  func junk() { guard let o = find(win(), 0, { s($0, "AXRole") == "AXOutline" }) else { fail("keine Ordnerleiste") }
    var alle = false, ok = false
    for r in ((a(o, "AXRows") as? [AXUIElement]) ?? []).prefix(25) { let n = kids(r).first.map { s($0, "AXTitle") + s($0, "AXDescription") } ?? ""
      if n.contains("Alle Konten") { alle = true } else if alle && n.contains("Junk-E-Mail") { set(r, "AXSelected", true as CFTypeRef); sleep(3); ok = (a(r, "AXSelected") as? Bool) == true; break } }
    if !ok { fail("Junk-Ordner nicht gewählt") } }
  junk()
  func match(_ x: String) -> Bool { x.contains("Absender: " + A[2]) && x.contains("Betreff: " + A[3]) && !x.contains("Unterhaltung,") }
  let h = rows().filter { match($0.1) }
  if h.count != 1 { show(); fail("Junk-Treffer: \(h.count) – nichts getan") }
  if let t = list() { set(t, "AXFocused", true as CFTypeRef); usleep(500_000) }
  set(h[0].0, "AXSelected", true as CFTypeRef); sleep(2)
  let sel = rows().filter { isSel($0.0) }
  guard sel.count == 1, match(sel[0].1), listFocus(), NSWorkspace.shared.frontmostApplication?.bundleIdentifier == "com.microsoft.Outlook" else { fail("Auswahl unsicher – nichts getan") }
  for down in [true, false] { CGEvent(keyboardEventSource: nil, virtualKey: 51, keyDown: down)?.postToPid(app.processIdentifier); usleep(60_000) }
  sleep(3)
  if let sh = kids(win()).first(where: { s($0, "AXRole") == "AXSheet" }) { fail("DIALOG: " + text(sh)) }
  print("Junk danach:"); show(); search(A[2]); show(); exit(0) }
search(A[2])
switch A[1] {
case "suche": show()
case "links":
  choose(false); sleep(3)
  func walk(_ e: AXUIElement, _ web: Bool, _ d: Int) { let r = s(e, "AXRole")
    if r == "AXOutline" || (r == "AXTable" && !web) || d > 60 { return }
    if r == "AXButton" && !web { let t = text(e); if t.contains("@") { print("KOPF", t) } }
    if r == "AXLink" { print("LINK", text(e).prefix(80), "->", (a(e, "AXURL") as? URL)?.absoluteString ?? "?"); return }
    for c in kids(e) { walk(c, web || r == "AXWebArea", d + 1) } }
  walk(win(), false, 0)
case "abmelden":
  choose(false); sleep(3)
  guard let l = find(win(), 0, { s($0, "AXRole") == "AXLink" && ((a($0, "AXURL") as? URL)?.absoluteString.hasSuffix("tokenTextView/unsubscribe") ?? false) }) else { fail("Outlook bietet hier keine Abmeldung an") }
  _ = press(l)
  func sheet() -> AXUIElement? { kids(win()).first { s($0, "AXRole") == "AXSheet" } }
  var sh: AXUIElement?; for _ in 0..<10 { sh = sheet(); if sh != nil { break }; usleep(300_000) }
  guard let d = sh, text(d).contains("von diesem Verteiler"), let b = find(d, 0, { s($0, "AXRole") == "AXButton" && s($0, "AXTitle") == "Abonnement kündigen" }) else { fail("kein Bestätigungsdialog") }
  _ = press(b)
  for _ in 0..<20 { if find(win(), 0, { s($0, "AXValue").contains("Abonnement gekündigt") }) != nil { print("Abonnement gekündigt"); exit(0) }; usleep(400_000) }
  fail("bestätigt, aber keine Rückmeldung von Outlook – Zustand prüfen")
case "menue":
  // nur lesen: Menüpunkte rund um Junk/Spam/Blockieren zeigen
  choose(false)
  func m(_ e: AXUIElement, _ p: String, _ d: Int) { if d > 8 { return }
    for c in kids(e) { let t = s(c, "AXTitle"); let q = t.isEmpty ? p : p + " > " + t
      if !t.isEmpty, q.range(of: "junk|spam|block|melden|phish", options: [.regularExpression, .caseInsensitive]) != nil { print("MENUE", q, "aktiv:", a(c, "AXEnabled") as? Bool ?? false) }
      m(c, q, d + 1) } }
  if let mb = a(ax, "AXMenuBar") { m(mb as! AXUIElement, "", 0) }
case "spam":
  choose(true)
  func item(_ e: AXUIElement, _ n: String, _ d: Int = 0) -> AXUIElement? { if d > 8 { return nil }
    for c in kids(e) { if s(c, "AXTitle") == n && s(c, "AXRole") == "AXMenuItem" { return c }; if let r = item(c, n, d + 1) { return r } }; return nil }
  guard let mb = a(ax, "AXMenuBar"), let i = item(mb as! AXUIElement, "Junk-E-Mail melden"), (a(i, "AXEnabled") as? Bool) == true else { fail("Menüpunkt nicht verfügbar") }
  _ = press(i); sleep(2)
  if let sh = kids(win()).first(where: { s($0, "AXRole") == "AXSheet" }) {
    guard text(sh).contains("Junk-E-Mail melden"), let b = find(sh, 0, { s($0, "AXRole") == "AXButton" && s($0, "AXTitle") == "Melden" }) else { fail("DIALOG: " + text(sh)) }
    _ = press(b); sleep(2); dankeWeg()
    if let n = kids(win()).first(where: { s($0, "AXRole") == "AXSheet" }) { fail("WEITERER DIALOG: " + text(n)) } }
  sleep(2); search(A[2]); show()
case "loesche":
  choose(true)
  for down in [true, false] { CGEvent(keyboardEventSource: nil, virtualKey: 51, keyDown: down)?.postToPid(app.processIdentifier); usleep(60_000) }
  sleep(3); search(A[2]); show()
default: fail("unbekannter Befehl")
}
