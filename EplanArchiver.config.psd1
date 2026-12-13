# ============================================================================
# EPLAN Archiver - Einstellungen
# ============================================================================
# Wird bei jedem Aufruf von EplanArchiver.ps1 gelesen.
# Relative Pfade gelten ab dem Skriptordner.
# ============================================================================
@{
    # Diese Verzeichnisse werden durchsucht (inkl. aller Unterordner)
    SearchPath  = @(
        'F:\Eplan'
    )

    # Diese Verzeichnisse werden NICHT durchsucht (inkl. aller Unterordner).
    # Platzhalter * und ? sind erlaubt, z. B. 'F:\Eplan\*\Archiv'
    ExcludePath = @(
        'F:\Eplan\Projekte2025'
    )

    # Hier landen Log und CSV-Liste
    OutputPath = 'C:\Temp'

    # Pfad zu 7z.exe (für .zw1-Archive). Leer = automatisch suchen.
    SevenZipPath = ''

    # ------------------------------------------------------------------------
    # SMTP-ZUGANG
    # ------------------------------------------------------------------------
    Smtp = @{
        Server   = 'smtp.example.com'
        Port     = 587            # 587 = STARTTLS, 25 = ohne Verschlüsselung
        UseSsl   = $true          # STARTTLS (Port 465 wird nicht unterstützt)

        From     = 'eplan@example.com'
        FromName = 'EPLAN'

        # Anmeldung. User leer = ohne Anmeldung senden (interner Relay).
        User     = ''

        # Passwort - eine der beiden Varianten:
        #  a) verschlüsselte Datei (empfohlen), anlegen mit: .\EplanArchiver.ps1 -SetSmtpPassword
        PasswordFile = 'EplanArchiver.smtp.pwd'
        #  b) Klartext
        Password = ''
    }

    # ------------------------------------------------------------------------
    # E-MAILS
    # ------------------------------------------------------------------------
    # Platzhalter: {Name} = Benutzer, {Count} = Anzahl Projekte, {Date} = heute (2026-12-31)
    #              (deutsch auch {Anzahl} und {Datum} = 31.12.2026)
    Mail = @{
        # Mail an jeden Benutzer mit seinen Projekten (englisch)
        Subject  = 'Please review your EPLAN projects ({Count})'
        Greeting = 'Hello {Name},'
        Intro    = 'the following EPLAN projects were last edited by you. Please review them and delete any projects that are no longer needed.'
        Closing  = 'This is an automatically generated email.'

        # Übersichtsmail mit allen Projekten an diese Adresse(n)
        OverviewTo      = @('ich@example.com')
        OverviewSubject = 'EPLAN-Projekte - Übersicht vom {Datum}'

        # PROBEBETRIEB: alle Benutzer-Mails an diese Adresse statt an die
        # Benutzer. Leer = Mails gehen an die Benutzer.
        RedirectTo = ''
    }
}
