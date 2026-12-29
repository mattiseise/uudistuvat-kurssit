<#
.SYNOPSIS
  Vikakortti: tekee harjoitusympäristöön yhden satunnaisen vian ja kertoo vain käyttäjän oireen.

.DESCRIPTION
  Suorita skripti SERVER25:llä harjoitustoimialueessa opetus.local.
  Skripti ei toimi muualla: se tarkistaa toimialueen ja palvelimen nimen ja lopettaa, jos ne eivät täsmää.

  Lue käyttöohje tehtävän sivulta. Älä lue koodia ennen kuin olet ratkaissut vian,
  sillä silloin tehtävästä katoaa se, mitä siinä harjoitellaan.

.PARAMETER Palauta
  Palauttaa ympäristön siihen tilaan, jossa se oli ennen vikaa, ja kirjaa lokiin, mikä vika oli.

.EXAMPLE
  .\vikakortti.ps1
  Tekee vian ja näyttää oireen.

.EXAMPLE
  .\vikakortti.ps1 -Palauta
  Kirjaa tuloksen lokiin ja palauttaa alkuperäisen tilan.
#>
#Requires -Version 5.1
#Requires -PSEdition Desktop
#Requires -RunAsAdministrator
#Requires -Modules ActiveDirectory

[CmdletBinding()]
param(
    [switch]$Palauta
)

$ErrorActionPreference = 'Stop'

$Toimialue = 'opetus.local'
$Palvelin  = 'SERVER25'
$Kansio    = 'C:\Vikakortti'
$Loki      = Join-Path $Kansio 'vikakortti-loki.txt'
$Tila      = Join-Path $Kansio 'tila.dat'

# --- Turvatarkistus: vain harjoitusympäristö -------------------------------

$kone = Get-CimInstance -ClassName Win32_ComputerSystem
if ($kone.Domain -ne $Toimialue -or $env:COMPUTERNAME -ne $Palvelin -or $kone.DomainRole -lt 4) {
    Write-Host "Tämä skripti toimii vain palvelimella $Palvelin toimialueessa $Toimialue." -ForegroundColor Red
    Write-Host 'Mitään ei muutettu.'
    exit 1
}

# --- Apufunktiot -----------------------------------------------------------

function Write-Loki {
    param([string]$Teksti)
    $rivi = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Teksti
    Add-Content -Path $Loki -Value $rivi -Encoding UTF8
}

function Get-Harjoituskayttaja {
    # Haetaan kirjautumisnimellä, koska vanha lyhyt tunnus voi olla eri opiskelijoilla erilainen.
    param([string]$Tunnus)
    $upn = "$Tunnus@$Toimialue"
    Get-ADUser -Filter "UserPrincipalName -eq '$upn'" -Properties MemberOf
}

function Get-Kortti {
    # Palauttaa ne kortit, jotka tässä ympäristössä voi tehdä juuri nyt.
    $kortit = @()

    # Tili pois käytöstä
    foreach ($h in @(
            @{ Tunnus = 'onni.jolanki';   Nimi = 'Onni Jolanki' },
            @{ Tunnus = 'marja.joensuu';  Nimi = 'Marja Joensuu' },
            @{ Tunnus = 'sade.kiviranta'; Nimi = 'Sade Kiviranta' })) {
        $u = Get-Harjoituskayttaja $h.Tunnus
        if ($u -and $u.Enabled) {
            $kortit += [pscustomobject]@{
                Laji   = 'Tili'
                Kohde  = $u.ObjectGUID.ToString()
                Lisa   = ''
                Oire   = "$($h.Nimi) soittaa: `"En pääse kirjautumaan koneelle.`""
                Selite = "Käyttäjän $($h.Nimi) tili oli poistettu käytöstä."
            }
        }
    }

    # Ryhmäjäsenyys puuttuu
    foreach ($h in @(
            @{ Tunnus = 'marja.joensuu'; Nimi = 'Marja Joensuu'; Ryhma = 'Matematiikka' },
            @{ Tunnus = 'onni.jolanki';  Nimi = 'Onni Jolanki';  Ryhma = 'Englanti' })) {
        $u = Get-Harjoituskayttaja $h.Tunnus
        $g = Get-ADGroup -Filter "Name -eq '$($h.Ryhma)'"
        if ($u -and $g -and ($u.MemberOf -contains $g.DistinguishedName)) {
            $kortit += [pscustomobject]@{
                Laji   = 'Ryhma'
                Kohde  = $u.ObjectGUID.ToString()
                Lisa   = $g.ObjectGUID.ToString()
                Oire   = "$($h.Nimi) kirjoittaa: `"Tehtävät-kansio ei enää aukea. Eilen se aukesi.`""
                Selite = "$($h.Nimi) oli poistettu ryhmästä $($h.Ryhma)."
            }
        }
    }

    # Ryhmän oikeus kansioon puuttuu
    $jako  = Get-SmbShare -Name 'Palautus' -ErrorAction SilentlyContinue
    $sade  = Get-Harjoituskayttaja 'sade.kiviranta'
    $luokka = Get-ADGroup -Filter "Name -eq 'Luokka1'"
    if ($jako -and $sade -and $luokka -and
        ($sade.MemberOf -contains $luokka.DistinguishedName) -and
        (Test-RyhmanOikeus -Polku $jako.Path -Sid $luokka.SID.Value)) {
        $kortit += [pscustomobject]@{
            Laji   = 'Kansio'
            Kohde  = $jako.Path
            Lisa   = $luokka.SID.Value
            Oire   = 'Sade Kiviranta kirjoittaa: "En näe Palautus-kansion tiedostoja."'
            Selite = 'Ryhmän Luokka1 oikeus Palautus-kansioon oli poistettu Security-välilehdeltä.'
        }
    }

    # Tulostimen jako pois
    $tulostin = Get-Printer -ErrorAction SilentlyContinue |
        Where-Object { $_.DriverName -like '*PCL6*' -and $_.Shared } |
        Select-Object -First 1
    if ($tulostin) {
        $kortit += [pscustomobject]@{
            Laji   = 'Tulostin'
            Kohde  = $tulostin.Name
            Lisa   = $tulostin.ShareName
            Oire   = 'Marja Joensuu soittaa: "En saa lisättyä PCL6-tulostinta koneelleni."'
            Selite = "Tulostimen $($tulostin.Name) jako oli otettu pois päältä."
        }
    }

    return $kortit
}

function Test-RyhmanOikeus {
    param([string]$Polku, [string]$Sid)
    $acl = (Get-Item -LiteralPath $Polku).GetAccessControl('Access')
    $saannot = $acl.GetAccessRules($true, $false, [System.Security.Principal.SecurityIdentifier])
    $osuma = $saannot | Where-Object {
        $_.IdentityReference.Value -eq $Sid -and $_.AccessControlType -eq 'Allow'
    }
    return [bool]$osuma
}

function Test-Korjattu {
    # Kertoo, onko opiskelija korjannut vian ennen palautusta.
    param($Vika)
    switch ($Vika.Laji) {
        'Tili' {
            return [bool](Get-ADUser -Identity $Vika.Kohde).Enabled
        }
        'Ryhma' {
            $u = Get-ADUser -Identity $Vika.Kohde -Properties MemberOf
            $g = Get-ADGroup -Identity $Vika.Lisa
            return ($u.MemberOf -contains $g.DistinguishedName)
        }
        'Kansio' {
            return (Test-RyhmanOikeus -Polku $Vika.Kohde -Sid $Vika.Lisa)
        }
        'Tulostin' {
            return [bool](Get-Printer -Name $Vika.Kohde).Shared
        }
    }
}

# Tila tallennetaan koodattuna, jotta syy ei paljastu vahingossa tiedostoa avattaessa.
function Save-Tila {
    param($Vika)
    $json = $Vika | ConvertTo-Json -Compress
    [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($json)) |
        Set-Content -Path $Tila -Encoding ASCII
}

function Read-Tila {
    $koodattu = Get-Content -Path $Tila -Raw
    [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($koodattu.Trim())) | ConvertFrom-Json
}

if (-not (Test-Path $Kansio)) {
    New-Item -Path $Kansio -ItemType Directory | Out-Null
}

# --- Palautus --------------------------------------------------------------

if ($Palauta) {
    if (-not (Test-Path $Tila)) {
        Write-Host 'Avointa vikaa ei ole, joten palautettavaa ei ole.'
        exit 0
    }

    $vika = Read-Tila
    $korjattu = Test-Korjattu $vika

    switch ($vika.Laji) {
        'Tili' {
            Enable-ADAccount -Identity $vika.Kohde
        }
        'Ryhma' {
            if (-not $korjattu) {
                Add-ADGroupMember -Identity $vika.Lisa -Members $vika.Kohde
            }
        }
        'Kansio' {
            $kohde = Get-Item -LiteralPath $vika.Kohde
            $acl = $kohde.GetAccessControl('Access')
            $acl.SetSecurityDescriptorSddlForm($vika.Sddl, 'Access')
            $kohde.SetAccessControl($acl)
        }
        'Tulostin' {
            # Myös jakonimi palautetaan, koska korjauksessa on voitu antaa uusi nimi.
            Set-Printer -Name $vika.Kohde -Shared $true -ShareName $vika.Lisa
        }
    }

    if ($korjattu) { $tulos = 'kyllä' } else { $tulos = 'ei' }
    Write-Loki "KORTTI $($vika.Numero) PÄÄTTYI. Vika: $($vika.Selite)"
    Write-Loki "KORTTI $($vika.Numero) Korjattu ennen palautusta: $tulos"
    Remove-Item -Path $Tila

    Write-Host ''
    Write-Host "Vika oli tämä: $($vika.Selite)"
    Write-Host "Korjattu ennen palautusta: $tulos"
    Write-Host 'Alkuperäinen asetus on palautettu.' -ForegroundColor Green
    Write-Host 'Jos lisäsit itse muita oikeuksia tai jäsenyyksiä, poista ne käsin.'
    Write-Host "Loki: $Loki"
    exit 0
}

# --- Uusi vika -------------------------------------------------------------

if (Test-Path $Tila) {
    $vika = Read-Tila
    Write-Host "Kortti $($vika.Numero) on vielä kesken. Oire on tämä:" -ForegroundColor Yellow
    Write-Host ''
    Write-Host $vika.Oire
    Write-Host ''
    Write-Host 'Kun olet valmis, suorita: .\vikakortti.ps1 -Palauta'
    exit 0
}

$kortit = @(Get-Kortti)
if ($kortit.Count -eq 0) {
    Write-Host 'Vikaa ei voitu tehdä, koska harjoitusten 6-8 käyttäjiä, kansioita tai tulostinta ei löytynyt.' -ForegroundColor Red
    Write-Host 'Mitään ei muutettu. Tarkista palvelinharjoitukset 6-8.'
    exit 1
}

# Arvotaan ensin vian laji ja sitten kohde, jotta jokainen laji on yhtä todennäköinen.
$laji = $kortit | Select-Object -ExpandProperty Laji -Unique | Get-Random
$vika = $kortit | Where-Object { $_.Laji -eq $laji } | Get-Random
$vika | Add-Member -NotePropertyName Numero -NotePropertyValue (Get-Random -Minimum 1000 -Maximum 10000)
$vika | Add-Member -NotePropertyName Sddl -NotePropertyValue ''

if ($vika.Laji -eq 'Kansio') {
    $acl = (Get-Item -LiteralPath $vika.Kohde).GetAccessControl('Access')
    $vika.Sddl = $acl.GetSecurityDescriptorSddlForm('Access')
}

# Tila talteen ennen muutosta, jotta palautus onnistuu, vaikka jokin keskeytyisi.
Save-Tila $vika

try {
    switch ($vika.Laji) {
        'Tili' {
            Disable-ADAccount -Identity $vika.Kohde
        }
        'Ryhma' {
            Remove-ADGroupMember -Identity $vika.Lisa -Members $vika.Kohde -Confirm:$false
        }
        'Kansio' {
            $kohde = Get-Item -LiteralPath $vika.Kohde
            $acl = $kohde.GetAccessControl('Access')
            $acl.PurgeAccessRules([System.Security.Principal.SecurityIdentifier]$vika.Lisa)
            $kohde.SetAccessControl($acl)
        }
        'Tulostin' {
            Set-Printer -Name $vika.Kohde -Shared $false
        }
    }
}
catch {
    $virhe = $_.Exception.Message
    # Jos muutos ehti tapahtua, alkutila säilytetään, jotta sen voi palauttaa.
    $ennallaan = $false
    try { $ennallaan = Test-Korjattu $vika } catch { $ennallaan = $false }
    if ($ennallaan) { Remove-Item -Path $Tila -ErrorAction SilentlyContinue }
    Write-Loki 'Vian tekeminen epäonnistui.'
    Write-Host 'Vian tekeminen epäonnistui. Katso tehtävän ohjeesta, mitä teet nyt. Ilmoitus on tämä:' -ForegroundColor Red
    Write-Host $virhe
    if (-not $ennallaan) {
        Write-Host 'Osa muutoksesta ehti tapahtua. Palauta asetus: .\vikakortti.ps1 -Palauta'
    }
    exit 1
}

Write-Loki "KORTTI $($vika.Numero) ALKOI palvelimella $env:COMPUTERNAME. Oire: $($vika.Oire)"

Write-Host ''
Write-Host "KORTTI $($vika.Numero)" -ForegroundColor Cyan
Write-Host $vika.Oire
Write-Host ''
Write-Host 'Etsi syy ja korjaa se. Varmista työasemalla, että käyttäjä pääsee jatkamaan.'
Write-Host 'Kirjaa käyttäjä ulos työasemalta ennen kuin toistat oireen.'
Write-Host 'Kun olet valmis, suorita: .\vikakortti.ps1 -Palauta'
