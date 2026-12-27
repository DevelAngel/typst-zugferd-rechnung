param([string]$Excel)
$ErrorActionPreference = 'Stop'

function Pruefe {
	if ($LASTEXITCODE -ne 0) {
		throw 'Externer Aufruf fehlgeschlagen'
	}
}

try {
	if (-not $Excel -or [IO.Path]::GetExtension($Excel) -ne '.xlsx') {
		throw 'Bitte eine Excel-Datei (Endung .xlsx) auf das Symbol ziehen'
	}
	
	$ziel = [IO.Path]::ChangeExtension((Convert-Path -LiteralPath $Excel), '.pdf')
	
	$mustang = "$PSScriptRoot\Mustang-CLI-2.27.0.jar"
	$w = Join-Path $env:TEMP ([guid]::NewGuid())
	Copy-Item "$PSScriptRoot\vorlage" $w -Recurse
	Copy-Item -LiteralPath $Excel "$w\eingabe.xlsx"
	
	typst compile --pdf-standard=a-3b "$w\rechnung.typ" "$w\r.pdf"; Pruefe
	java -jar $mustang --action extract --source "$w\r.pdf" --out "$w\x.xml"; Pruefe
	java -jar $mustang --action combine --source "$w\r.pdf" --source-xml "$w\x.xml" --out "$w\o.pdf" --format fx --version 1 --profile E --no-additional-attachments; Pruefe
	java -jar $mustang --action validate --source "$w\o.pdf"; Pruefe
	
	Copy-Item "$w\o.pdf" -Destination $ziel
	Invoke-Item -LiteralPath $ziel
} catch {
	Write-Host "Keine Rechnung erstellt: $_" -ForegroundColor Red
	Read-Host 'Enter zum Schliessen'
	exit 1
}
Write-Host "Rechnung erstellt: $ziel" -ForegroundColor Green
Read-Host 'Enter zum Schliessen'
exit 0