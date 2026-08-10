# =============================================================================
#  Stop-Hook: Doku-Pflicht pruefen (siehe CLAUDE.md, Abschnitt "Doku-Pflicht")
#
#  Vergleicht die geaenderten Dateien im Arbeitsbaum mit den Doku-Dateien,
#  die dazu mitgezogen werden muessen. Fehlt eine, blockiert der Hook das
#  Ende des Turns einmalig und nennt konkret, was nachzutragen ist.
#
#  Exit 0 = alles gut / Exit 2 = stderr geht an Claude zurueck.
# =============================================================================

$ErrorActionPreference = 'Stop'

# stdin lesen: enthaelt u. a. stop_hook_active - verhindert Endlosschleifen
$raw = [Console]::In.ReadToEnd()
try { $payload = $raw | ConvertFrom-Json } catch { $payload = $null }
if ($payload -and $payload.stop_hook_active -eq $true) { exit 0 }

$repo = $env:CLAUDE_PROJECT_DIR
if ([string]::IsNullOrWhiteSpace($repo)) { $repo = (Get-Location).Path }
Set-Location $repo

# Geaenderte + neue Dateien (Pfade mit / wie von git ausgegeben)
$changed = @(git status --porcelain --untracked-files=all 2>$null |
    ForEach-Object { $_.Substring(3).Trim('"') })
if ($changed.Count -eq 0) { exit 0 }

function Touched($pattern) { @($changed | Where-Object { $_ -like $pattern }).Count -gt 0 }

$doku = @{
    Abfragen   = Touched 'docs/Abfragen.md'
    Datenmodell= Touched 'docs/Datenmodell.md'
    VBA        = Touched 'docs/VBA-Module.md'
    Felder     = Touched '*Feldnamen*'
}

$fehlt = New-Object System.Collections.Generic.List[string]

# 1) Abfragen geaendert -> Inventar + Feldliste
$abfragen = @($changed | Where-Object { $_ -like 'Abfragen/*' -and $_ -notlike '*.md' })
if ($abfragen.Count -gt 0) {
    if (-not $doku.Abfragen) {
        $fehlt.Add("docs/Abfragen.md - Abfragen geaendert: " + (($abfragen | Select-Object -First 5) -join ', '))
    }
    if (-not $doku.Felder) {
        $fehlt.Add("Feldnamen_Uebersicht.txt - Abfragefelder pruefen (Feldname | Typ | Beschreibung)")
    }
}

# 2) VBA-Module geaendert -> Modulinventar
$vbaNeu = @($changed | Where-Object { $_ -like 'VBA/*' })
if ($vbaNeu.Count -gt 0 -and -not $doku.VBA) {
    $fehlt.Add("docs/VBA-Module.md - VBA geaendert: " + (($vbaNeu | Select-Object -First 5) -join ', '))
}

# 3) Setup-Module legen Tabellenfelder an -> Feldliste + evtl. Datenmodell
$setup = @($changed | Where-Object { $_ -like 'VBA/modSetup*' -or $_ -like 'VBA/modBericht*' })
if ($setup.Count -gt 0 -and -not $doku.Felder) {
    $fehlt.Add("Feldnamen_Uebersicht.txt - Setup-Modul geaendert (" + ($setup -join ', ') + "), neue Tabellenfelder dokumentieren")
}

if ($fehlt.Count -eq 0) { exit 0 }

$msg = @"
DOKU-PFLICHT NICHT ERFUELLT (CLAUDE.md -> Regeln -> Doku-Pflicht).
Nachtragen, bevor der Task als fertig gilt:

$(($fehlt | ForEach-Object { "  - $_" }) -join "`n")

Ist die Aenderung fachlich ohne Doku-Auswirkung (z. B. nur Formatierung),
sag das dem Nutzer ausdruecklich in einem Satz und mach weiter.
"@
[Console]::Error.WriteLine($msg)
exit 2
