# Liste „Investitionsantrag" auf sites/gruppe_zaigler anlegen (Reiter Investitionen der App, Werk ZAI).
# Felder wie das Forms-Formular „Investitionsantrag" in Eisenberg, Status je Genehmigungsstufe.
# Ohne -Schreiben: Probelauf mit dem az-Token (nur lesen). Mit -Schreiben: Anmeldung per Gerätecode
# (Sites.Manage.All), Liste anlegen, fehlende Spalten ergänzen. Mehrfach ausführbar: Was da ist, bleibt.
# Die Spalten sind nicht Pflicht in SharePoint, die App prüft die Pflichtfelder selbst. Sonst müsste
# jeder spätere Flow-Schritt „Element aktualisieren" alle Pflichtfelder mitschicken.
#Requires -Version 7
param([switch]$Schreiben)
$ErrorActionPreference = 'Stop'
$G = 'https://graph.microsoft.com/v1.0'
$SITEPFAD = '/sites/dihag.sharepoint.com:/sites/gruppe_zaigler'
$LISTE = 'Investitionsantrag'

# Reihenfolge der Stufen wie in investition.js (INV_STUFEN)
$STUFEN = @('Fachbereichsleitung', 'Werkleitung', 'Kaufmännische Leitung', 'Geschäftsführung', 'Holding', 'Controlling')
$STATUS = @($STUFEN | ForEach-Object { "In Genehmigung ($_)" }) + @($STUFEN | ForEach-Object { "Nicht genehmigt ($_)" }) + @('Genehmigt', 'Bestellt', 'Abgenommen', 'Zurückgezogen')

function Text($name, $anzeige, [switch]$Mehrzeilig) {
    $t = [ordered]@{}; if ($Mehrzeilig) { $t.allowMultipleLines = $true; $t.linesForEditing = 6; $t.textType = 'plain' }
    [ordered]@{ name = $name; displayName = $anzeige; text = $t }
}
function Wahl($name, $anzeige, $werte) { [ordered]@{ name = $name; displayName = $anzeige; choice = [ordered]@{ allowTextEntry = $false; choices = @($werte); displayAs = 'dropDownMenu' } } }
function Zahl($name, $anzeige, $stellen = 'two') { [ordered]@{ name = $name; displayName = $anzeige; number = [ordered]@{ decimalPlaces = $stellen } } }
function Datum($name, $anzeige) { [ordered]@{ name = $name; displayName = $anzeige; dateTime = [ordered]@{ format = 'dateOnly' } } }

$SPALTEN = @(
    (Text 'Abteilung' 'Abteilung')
    (Wahl 'EigenstaendigNutzbar' 'Eigenständig nutzbare Anlage' @('ja', 'nein'))
    (Wahl 'WesentlicheVerbesserung' 'Wesentliche Verbesserung einer bestehenden Anlage' @('ja', 'nein'))
    (Wahl 'ImInvestitionsplan' 'Im Investitionsplan enthalten' @('Ja', 'Nein'))
    (Wahl 'ArtDerInvestition' 'Art der Investition' @('Ersatz', 'Rationalisierung', 'Kapazitätserweiterung', 'Umwelt oder Arbeitssicherheit', 'Qualität'))
    (Text 'Beschreibung' 'Beschreibung' -Mehrzeilig)
    (Text 'AusfuehrendeFirmen' 'Ausführende Firmen')
    (Text 'Kostenstelle' 'Kostenstelle')
    (Datum 'GeplanterBeginn' 'Geplanter Beginn')
    (Datum 'GeplanteFertigstellung' 'Geplante Fertigstellung')
    (Zahl 'Ausgaben' 'Vorgesehene Ausgaben (€)')
    (Zahl 'Zahlung1bis3' 'Zahlung Monat 1 bis 3 (%)' 'none')
    (Zahl 'Zahlung4bis6' 'Zahlung Monat 4 bis 6 (%)' 'none')
    (Zahl 'Zahlung7bis12' 'Zahlung Monat 7 bis 12 (%)' 'none')
    (Wahl 'Status' 'Status' $STATUS)
    (Text 'Verlauf' 'Genehmigungsverlauf' -Mehrzeilig)
    (Text 'Investitionsnummer' 'Investitionsnummer (Innenauftrag)')
    (Text 'Anlagenummer' 'Anlagenummer')
    (Wahl 'Bestellt' 'Bestellt' @('Ja', 'Nein'))
    (Text 'Bestellnummer' 'Bestellnummer')
    (Datum 'DatumAbnahme' 'Datum Abnahme Anlage')
    (Text 'RechnungZahlung' 'Rechnung/Zahlung')
)

if ($Schreiben) {
    if (-not (Get-Command Connect-MgGraph -ErrorAction SilentlyContinue)) { throw 'Das Modul Microsoft.Graph.Authentication fehlt.' }
    $ctx = $null; try { $ctx = Get-MgContext } catch { }
    if (-not $ctx -or $ctx.Scopes -notcontains 'Sites.Manage.All') {
        Write-Host 'Anmeldung: Code im Browser eingeben und mit deinem Konto anmelden.' -ForegroundColor Cyan
        Connect-MgGraph -Scopes 'Sites.Manage.All' -UseDeviceCode -NoWelcome -ErrorAction Stop
        $ctx = Get-MgContext
    }
    Write-Host "Angemeldet als $($ctx.Account)"
} else {
    $TOKEN = az account get-access-token --resource https://graph.microsoft.com --query accessToken -o tsv
    if (-not $TOKEN) { throw 'Kein az-Token.' }
}
function Graph([string]$Methode, [string]$Pfad, $Body = $null) {
    $url = $G + $Pfad
    $json = if ($null -ne $Body) { $Body | ConvertTo-Json -Depth 20 -Compress -EscapeHandling EscapeNonAscii } else { $null }
    if ($Schreiben) {
        $p = @{ Method = $Methode; Uri = $url; OutputType = 'PSObject' }
        if ($json) { $p.Body = $json; $p.ContentType = 'application/json' }
        return Invoke-MgGraphRequest @p
    }
    if ($Methode -ne 'GET') { throw "Probelauf schreibt nicht ($Methode $Pfad)" }
    return Invoke-RestMethod -Method Get -Uri $url -Headers @{ Authorization = "Bearer $TOKEN" }
}
function Fehlertext($e) { $m = $e.Exception.Message; if ($e.ErrorDetails.Message) { $m = $e.ErrorDetails.Message }; ($m -replace '\s+', ' ').Substring(0, [Math]::Min(300, $m.Length)) }

$site = Graph GET $SITEPFAD
$lst = @((Graph GET "/sites/$($site.id)/lists?`$select=id,displayName&`$top=500").value) | Where-Object { $_.displayName.Trim() -ieq $LISTE } | Select-Object -First 1
if (-not $lst) {
    if (-not $Schreiben) {
        Write-Host "Liste $LISTE fehlt auf gruppe_zaigler und wird angelegt, mit $($SPALTEN.Count) Spalten:"
        foreach ($sp in $SPALTEN) { Write-Host ("  {0,-26} {1}" -f $sp.name, $sp.displayName) }
        Write-Host "  Status-Werte: $($STATUS -join ' | ')"
        Write-Host "`nProbelauf, nichts geschrieben. Anlegen mit: .\investition-liste-zai.ps1 -Schreiben"
        exit 0
    }
    try {
        $lst = Graph POST "/sites/$($site.id)/lists" ([ordered]@{ displayName = $LISTE; description = 'Investitionsanträge ZAI, erfasst in der Bedarfsanfrage-App (Reiter Investitionen).'; list = [ordered]@{ template = 'genericList' } })
        Write-Host "Liste angelegt ($($lst.id))"
    } catch {
        $t = Fehlertext $_
        if ($t -match 'accessDenied|Access denied|403') { Write-Host 'Kein Recht auf der ZAI-Site. Bitte mit einem Besitzer-Konto anmelden.' -ForegroundColor Yellow; exit 1 }
        throw
    }
} else { Write-Host "Liste $LISTE gibt es schon ($($lst.id)), es kommen nur fehlende Spalten dazu." }

$da = @((Graph GET "/sites/$($site.id)/lists/$($lst.id)/columns").value)
$fehler = 0
$titel = $da | Where-Object { $_.name -eq 'Title' } | Select-Object -First 1
if ($titel -and $titel.displayName -ne 'Bezeichnung') {
    if ($Schreiben) { [void](Graph PATCH "/sites/$($site.id)/lists/$($lst.id)/columns/$($titel.id)" @{ displayName = 'Bezeichnung' }); Write-Host '  Title heißt jetzt Bezeichnung' }
    else { Write-Host '  Title wird in Bezeichnung umbenannt' }
}
foreach ($sp in $SPALTEN) {
    $vorhanden = $da | Where-Object { $_.name -ceq $sp.name } | Select-Object -First 1
    if ($vorhanden) {
        if ($sp.choice -and (($vorhanden.choice.choices -join '|') -ne ($sp.choice.choices -join '|'))) {
            if ($Schreiben) { [void](Graph PATCH "/sites/$($site.id)/lists/$($lst.id)/columns/$($vorhanden.id)" @{ choice = $sp.choice }); Write-Host "  ~ $($sp.name): Auswahlwerte angeglichen" }
            else { Write-Host "  ~ $($sp.name): Auswahlwerte werden angeglichen" }
        }
        continue
    }
    if (-not $Schreiben) { Write-Host "  + $($sp.name) fehlt und wird angelegt"; continue }
    try {
        $neu = Graph POST "/sites/$($site.id)/lists/$($lst.id)/columns" $sp
        if ($neu.name -cne $sp.name) { Write-Host "  ! $($sp.name) heißt intern $($neu.name)" -ForegroundColor Yellow; $fehler++ }
        else { Write-Host "  + $($sp.name)" }
    } catch { $fehler++; Write-Host "  FEHLT $($sp.name): $(Fehlertext $_)" -ForegroundColor Red }
}
if (-not $Schreiben) { Write-Host "`nProbelauf, nichts geschrieben. Anlegen mit: .\investition-liste-zai.ps1 -Schreiben"; exit 0 }
$nach = @((Graph GET "/sites/$($site.id)/lists/$($lst.id)/columns").value)
$ok = @($SPALTEN | Where-Object { $_.name -cin @($nach.name) }).Count
Write-Host "Gegenprobe: $ok von $($SPALTEN.Count) Spalten da."
if ($fehler) { Write-Host "$fehler Spalten mit Problemen, bitte Claude die Ausgabe zeigen." -ForegroundColor Red; exit 1 }
Write-Host 'Fertig. Der Reiter Investitionen in der App (Werk ZAI, Admin) kann jetzt speichern.' -ForegroundColor Green
