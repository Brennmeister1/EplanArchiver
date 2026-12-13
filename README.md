# EPLAN Archiver

Sucht EPLAN-Projekte (`.elk`/`.edb` und `.zw1`) in den eingestellten Ordnern und verschickt per SMTP:

- an **jeden Benutzer** (letzter Bearbeiter laut Projekt) eine englische Mail mit allen seinen Projekten, mit der Bitte, sie zu prüfen und nicht mehr benötigte zu löschen
- eine **Übersichtsmail** mit allen Projekten an dich, die Liste hängt als CSV an

Projekte werden nur gelesen, nie verschoben oder verändert. Voraussetzungen: Windows PowerShell 5.1, für `.zw1`-Archive 7-Zip.

## Anleitung

1. **`EplanArchiver.config.psd1` anpassen:** Suchpfade, ausgenommene Pfade, SMTP-Server, Absender und deine Adresse für die Übersicht (`Mail.OverviewTo`).
2. **SMTP-Passwort speichern** (nur nötig, wenn `Smtp.User` gesetzt ist):
   ```powershell
   .\EplanArchiver.ps1 -SetSmtpPassword
   ```
3. **SMTP prüfen:**
   ```powershell
   .\EplanArchiver.ps1 -TestMail "ich@firma.de"
   ```
4. **Probelauf**, zeigt nur an, wer welche Mail bekäme:
   ```powershell
   .\EplanArchiver.ps1 -DryRun
   ```
5. **Optional Probebetrieb:** `Mail.RedirectTo = 'ich@firma.de'` setzen, dann kommen alle Benutzer-Mails bei dir an.
6. **Echter Lauf:**
   ```powershell
   .\EplanArchiver.ps1
   ```

Die Mails gehen bei jedem Aufruf raus.

## Einstellungen (`EplanArchiver.config.psd1`)

| Eintrag | Bedeutung |
|---|---|
| `SearchPath` | Ordner, die samt Unterordnern durchsucht werden |
| `ExcludePath` | Ordner, die samt Unterordnern übersprungen werden; `*` und `?` erlaubt |
| `OutputPath` | Ordner für Log und CSV |
| `SevenZipPath` | Pfad zu `7z.exe`; leer = automatisch suchen |
| `Smtp.Server` / `Port` / `UseSsl` | Mailserver; 587 mit STARTTLS oder 25 ohne (465 geht nicht) |
| `Smtp.From` / `FromName` | Absender |
| `Smtp.User` | Anmeldename; leer = ohne Anmeldung (interner Relay) |
| `Smtp.PasswordFile` / `Password` | Passwort, siehe unten |
| `Mail.Subject` / `Greeting` / `Intro` / `Closing` | Texte der Benutzer-Mail; Platzhalter `{Name}`, `{Count}`, `{Date}` |
| `Mail.OverviewTo` / `OverviewSubject` | Empfänger und Betreff der Übersichtsmail |
| `Mail.RedirectTo` | Probebetrieb: alle Benutzer-Mails an diese Adresse |

Suchpfade lassen sich einmalig per Parameter überschreiben:

```powershell
.\EplanArchiver.ps1 -Pfad "F:\Eplan" -Ausnehmen "F:\Eplan\Projekte2025"
```

## SMTP-Passwort

**a) Verschlüsselte Datei (empfohlen):** `-SetSmtpPassword` legt `EplanArchiver.smtp.pwd` an. Selbst verschlüsseln geht genauso:

```powershell
Read-Host "SMTP-Passwort" -AsSecureString | ConvertFrom-SecureString | Set-Content .\EplanArchiver.smtp.pwd
```

- Windows verschlüsselt die Datei (DPAPI), entschlüsseln kann sie nur derselbe Windows-Benutzer auf demselben PC.
- Für einen anderen PC oder Benutzer legst du sie dort neu an.
- `*.pwd` steht in der `.gitignore` und landet nicht auf GitHub.

**b) Klartext:** `Smtp.Password = '...'`. Wird nur benutzt, wenn die Datei aus a) fehlt. Achtung: die config ist im Git-Repo, ein Passwort darin landet beim nächsten Push auf GitHub.

## Ausgabe

- **Mails:** eine pro Benutzer mit E-Mail-Adresse im Projekt, dazu die Übersicht. Projekte ohne Adresse stehen nur in der Übersicht.
- **`EPLAN_Projects.csv`:** alle Projekte (Email, Name, Project, Last modified, Type, Path, Note); Trennzeichen `;`.
- **`EPLAN_Archiver.log`:** Protokoll jedes Laufs, auch beim Dry-Run.

## Hinweise

- **E-Mail und Name:** stammen aus der `ProjectInfo.xml` des Projekts, Feld „Letzter Bearbeiter“ (Property-ID 3013 bzw. 3011). Die IDs gelten für deutsche und englische Projekte.
- **Letzte Änderung:** Property-ID 10023, ersatzweise das Dateidatum.
- **`.zw1`-Archive:** Aus dem Archiv wird nur die `ProjectInfo.xml` ausgelesen.
- **Fehler:** Schlägt eine Mail fehl, steht das im Log und in der Übersicht. Die übrigen Mails werden trotzdem verschickt.
