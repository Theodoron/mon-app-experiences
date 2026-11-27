$ErrorActionPreference = "Stop"

$root = Resolve-Path (Join-Path $PSScriptRoot "..")
$dist = Join-Path $root "dist"
$outDir = Join-Path $root "scorm"
$zipPath = Join-Path $outDir "fiches-experience-scorm.zip"
$title = "Fiches Experience"

Set-Location $root

Write-Host "Building application..."
npm run build

if (!(Test-Path $dist)) {
  throw "The dist folder was not generated."
}

function Escape-Xml([string] $value) {
  return [System.Security.SecurityElement]::Escape($value)
}

$distUri = New-Object System.Uri (($dist.TrimEnd("\") + "\"))

$fileEntries = Get-ChildItem -Path $dist -File -Recurse |
  Where-Object { $_.Name -ne "imsmanifest.xml" } |
  Sort-Object FullName |
  ForEach-Object {
    $fileUri = New-Object System.Uri $_.FullName
    $relativePath = [System.Uri]::UnescapeDataString($distUri.MakeRelativeUri($fileUri).ToString())
    "      <file href=""$(Escape-Xml $relativePath)"" />"
  }

$filesXml = $fileEntries -join [Environment]::NewLine

$manifest = @"
<?xml version="1.0" encoding="UTF-8"?>
<manifest identifier="fiches-experience-scorm" version="1.0"
  xmlns="http://www.imsglobal.org/xsd/imscp_v1p1"
  xmlns:adlcp="http://www.adlnet.org/xsd/adlcp_v1p3"
  xmlns:adlseq="http://www.adlnet.org/xsd/adlseq_v1p3"
  xmlns:adlnav="http://www.adlnet.org/xsd/adlnav_v1p3"
  xmlns:imsss="http://www.imsglobal.org/xsd/imsss"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <metadata>
    <schema>ADL SCORM</schema>
    <schemaversion>2004 4th Edition</schemaversion>
  </metadata>
  <organizations default="org-fiches-experience">
    <organization identifier="org-fiches-experience">
      <title>$title</title>
      <item identifier="item-fiches-experience" identifierref="res-fiches-experience">
        <title>$title</title>
        <imsss:sequencing>
          <imsss:controlMode choice="true" flow="true" />
        </imsss:sequencing>
      </item>
    </organization>
  </organizations>
  <resources>
    <resource identifier="res-fiches-experience" type="webcontent" adlcp:scormType="sco" href="index.html">
$filesXml
    </resource>
  </resources>
</manifest>
"@

Set-Content -Path (Join-Path $dist "imsmanifest.xml") -Value $manifest -Encoding UTF8

New-Item -ItemType Directory -Path $outDir -Force | Out-Null
if (Test-Path $zipPath) {
  Remove-Item -LiteralPath $zipPath -Force
}

Write-Host "Creating SCORM package..."
Compress-Archive -Path (Join-Path $dist "*") -DestinationPath $zipPath -Force

Write-Host "SCORM package ready:"
Write-Host $zipPath
