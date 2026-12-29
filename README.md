# outlook-postfacher-bereinigen

Kleine Swift-Helfer, die die neue Outlook-App auf dem Mac über die Bedienungshilfen steuern:
Werbemails in allen Postfächern finden, abmelden, als Junk melden und in den Papierkorb verschieben.

## Voraussetzungen

- macOS mit Xcode Command Line Tools (`swiftc`)
- Outlook läuft, Oberfläche auf Deutsch, „Alle Konten“ in der Seitenleiste ist aufgeklappt
- Freigabe unter Systemeinstellungen > Datenschutz & Sicherheit > Bedienungshilfen

## Übersetzen

```bash
for f in *.swift; do swiftc -o "${f%.swift}" "$f"; done
```

## Lesen

| Aufruf | Zeigt |
|---|---|
| `./outlook-liste ordner` | Seitenleiste mit Konten und Ordnern |
| `./outlook-liste posteingang` | gemeinsamer Posteingang, Ansicht „Relevant“ |
| `./outlook-andere posteingang` | gemeinsamer Posteingang, Ansicht „Andere“ |
| `./outlook-junk x` | gemeinsamer Junk-Ordner |
| `./outlook-papierkorb x` | gemeinsamer Ordner „Gelöschte Elemente“ |

## Bearbeiten

| Aufruf | Wirkung |
|---|---|
| `./outlook suche "Absender"` | sucht in allen Postfächern |
| `./outlook links "Absender" "Betreffanfang"` | zeigt Empfängerkonto und Links der Mail |
| `./outlook abmelden "Absender" "Betreffanfang"` | nutzt Outlooks eigene Abmeldung |
| `./outlook spam "Absender" "Betreffanfang" [Ordner]` | meldet die Mail als Junk |
| `./outlook junkloesche "Absender" "Betreffanfang"` | verschiebt sie aus Junk in den Papierkorb |
| `./outlook loesche "Absender" "Betreffanfang" [Ordner]` | verschiebt sie aus dem Ordner in den Papierkorb |

`Ordner` ist ohne Angabe „Posteingang“. Löschen und Melden arbeiten nur bei genau einem Treffer.
Es wird nie endgültig gelöscht.

## Regeln

- Seriöse Newsletter erst abmelden, dann löschen.
- Spam und Phishing nie abmelden und nichts anklicken, nur melden und löschen.
- Absender, die auch Rechnungen oder Codes schicken, nicht als Junk melden.
- Die Suche erfasst den Junk-Ordner nicht. Nach einem Fehler zuerst mit `suche` den Zustand lesen.

Ausgaben der Helfer enthalten private Mailinhalte und gehören nicht in dieses Repository.

## Kurzbefehl

In einer Claude-Sitzung mit diesem Repository: `/werbung` oder `/werbung Absender1, Absender2`.
