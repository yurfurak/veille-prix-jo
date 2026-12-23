# =====================================================================================
#  VeillePrixJO - relevé quotidien des prix de médicaments publiés au Journal officiel
#
#  Ce programme :
#    1. télécharge les archives publiques du Journal officiel déposées chaque jour par la
#       DILA (administration qui publie le Journal officiel et Légifrance) ;
#    2. en extrait les prix de médicaments, leur code UCD ou CIP et leur date d'effet ;
#    3. les compare, sur ce poste uniquement, à l'export des produits de l'hôpital ;
#    4. écrit un classeur Excel.
#  Il ne transmet aucune donnée : les seules connexions sont des téléchargements.
#
#  Compatible avec Windows PowerShell 5.1, présent dans Windows 10 et 11.
#  Excel n'est pas nécessaire pour produire le classeur.
# =====================================================================================
[CmdletBinding()]
param(
    # Quotidien : relevé normal. Test : vérification du programme. Comparer : contrôle face à un classeur de référence.
    # Installer : création de la tâche planifiée de Windows qui lance le relevé chaque matin.
    [ValidateSet('Quotidien', 'Test', 'Comparer', 'Installer')][string]$Mode = 'Quotidien',
    # Dossier du programme.
    [string]$Dossier = '',
    # Classeur de référence, pour le mode Comparer.
    [string]$Reference = '',
    # Dossier où écrire le fichier prix.json, lu par la page web. Dans ce cas, aucun export de produits n'est utilisé.
    [string]$Publication = ''
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
if (-not $Dossier) { $Dossier = $PSScriptRoot }
$script:Version = '2.1'
$script:Inv = [Globalization.CultureInfo]::InvariantCulture
$script:Fr = New-Object Globalization.CultureInfo('fr-FR')
$script:Alertes = New-Object System.Collections.ArrayList
$script:FichierJournal = ''
$script:FichierAvancement = ''

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:Modele = @('N° Pdt', 'Référence', 'Stock total', 'Nom', 'Référence four.', 'Fournisseur', 'Numéro de marché', 'UCD 13', 'CIP 13', 'T2A')
$script:ChampsPrix = @('pfht', 'ppttc', 'tfr', 'cession', 'tr', 'plv', 'tu')

# ---------------------------------------------------------------------------- outils
function Write-Journal([string]$Texte, [string]$Niveau = 'INFO') {
    $ligne = '{0:yyyy-MM-dd HH:mm:ss}  {1,-9} {2}' -f (Get-Date), $Niveau, $Texte
    if ($script:FichierJournal) { [IO.File]::AppendAllText($script:FichierJournal, $ligne + "`r`n", (New-Object Text.UTF8Encoding($true))) }
    if ($Niveau -eq 'INFO') { Write-Host $Texte } else { Write-Host "$Niveau : $Texte" -ForegroundColor Yellow }
}

# Indique à la fenêtre du programme où en est la recherche.
function Set-Avancement([int]$Pourcent, [string]$Texte) {
    if (-not $script:FichierAvancement) { return }
    try { [IO.File]::WriteAllText($script:FichierAvancement, "$Pourcent|$Texte", (New-Object Text.UTF8Encoding($false))) } catch { Write-Verbose 'Avancement non écrit.' }
}

function Add-Alerte([string]$Texte) {
    [void]$script:Alertes.Add($Texte)
    Write-Journal $Texte 'ATTENTION'
}

function New-Dossier([string]$Chemin) {
    if (-not (Test-Path -LiteralPath $Chemin)) { [void](New-Item -ItemType Directory -Path $Chemin -Force) }
}

function Read-Parametres([string]$Fichier) {
    $p = @{}
    if (-not (Test-Path -LiteralPath $Fichier)) { throw "Le fichier de réglages est introuvable : $Fichier" }
    foreach ($ligne in [IO.File]::ReadAllLines($Fichier, [Text.Encoding]::UTF8)) {
        $l = $ligne.Trim()
        if ($l -eq '' -or $l.StartsWith('#')) { continue }
        $i = $l.IndexOf('=')
        if ($i -lt 1) { throw "Ligne incompréhensible dans le fichier de réglages : $l" }
        $p[$l.Substring(0, $i).Trim()] = $l.Substring($i + 1).Trim().Trim('"')
    }
    return $p
}

function Save-Csv($Lignes, [string]$Fichier) {
    $texte = @($Lignes | ConvertTo-Csv -NoTypeInformation -Delimiter ';')
    $tmp = $Fichier + '.tmp'
    [IO.File]::WriteAllText($tmp, (($texte -join "`r`n") + "`r`n"), (New-Object Text.UTF8Encoding($true)))
    if (Test-Path -LiteralPath $Fichier) { Remove-Item -LiteralPath $Fichier -Force }
    Move-Item -LiteralPath $tmp -Destination $Fichier
}

function Get-SansAccent([string]$s) {
    $sb = New-Object Text.StringBuilder
    foreach ($c in $s.Normalize([Text.NormalizationForm]::FormD).ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($c) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$sb.Append($c) }
    }
    return $sb.ToString().ToUpperInvariant()
}

# Le treizième chiffre d'un code UCD ou CIP se calcule à partir des douze premiers.
function Test-Code13([string]$Code) {
    if ($Code -notmatch '^\d{13}$') { return $false }
    $s = 0
    for ($i = 0; $i -lt 12; $i++) { $v = [int][string]$Code[$i]; if ($i % 2) { $s += 3 * $v } else { $s += $v } }
    return (((10 - ($s % 10)) % 10) -eq [int][string]$Code[12])
}

function ConvertTo-Prix([string]$s) {
    $t = [regex]::Replace($s, '[\s\u00A0\u202F€]', '').Replace(',', '.')
    if ($t -match '^\d+(\.\d+)?$') { return [decimal]::Parse($t, $script:Inv) }
    return $null
}

function Format-DateFr([string]$iso) {
    if ($iso -match '^(\d{4})-(\d\d)-(\d\d)$') { return "$($Matches[3])/$($Matches[2])/$($Matches[1])" }
    return $iso
}

# ---------------------------------------------------------------------------- téléchargement
function New-ClientWeb {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $c = New-Object Net.WebClient
    $c.Headers.Add('User-Agent', "VeillePrixJO/$script:Version")
    if ($c.Proxy) { $c.Proxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials }
    return $c
}

function Invoke-AvecReprise([scriptblock]$Action, [string]$Quoi) {
    for ($essai = 1; $essai -le 3; $essai++) {
        try { return (& $Action) }
        catch {
            if ($essai -eq 3) { throw "$Quoi : $($_.Exception.Message)" }
            Start-Sleep -Seconds (2 * $essai)
        }
    }
}

function Get-ListeArchives([string]$Adresse) {
    $html = Invoke-AvecReprise { (New-ClientWeb).DownloadString($Adresse) } "La liste des archives est inaccessible à l'adresse $Adresse"
    $noms = @([regex]::Matches($html, 'JORF_\d{8}-\d{6}\.tar\.gz') | ForEach-Object { $_.Value } | Sort-Object -Unique)
    if ($noms.Count -eq 0) { throw "Aucune archive trouvée à l'adresse $Adresse. Le site a peut-être changé." }
    return , $noms
}

# ---------------------------------------------------------------------------- lecture d'une archive
$script:Mois = @{ 'janvier' = 1; 'fevrier' = 2; 'mars' = 3; 'avril' = 4; 'mai' = 5; 'juin' = 6; 'juillet' = 7; 'aout' = 8; 'septembre' = 9; 'octobre' = 10; 'novembre' = 11; 'decembre' = 12 }
$opt = [Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant, Compiled'
$script:ReTitre = New-Object Regex('<TITRE_TXT[^>]*>([^<]*)</TITRE_TXT>', $opt)
$script:ReTexte = New-Object Regex('<TEXTE\s[^>]*>', $opt)
$script:ReUtile = New-Object Regex('prix.*(sp[ée]cialit|m[ée]dicament)|tarifs?\s+unifi[ée]|tarif de responsabilit[ée] et le prix limite|tarifs?\s+forfaitaires?\s+de\s+responsabilit|avis\s+(modificatif|modifiant|rectificatif).*(pharmaceutique|m[ée]dicament)|radiation de la liste des sp[ée]cialit[ée]s pharmaceutiques prises en charge en sus', $opt)
$script:ReSuspect = New-Object Regex('PFHT|34008 \d{3} \d{3} \d \d.*(tarif|prix)', $opt)

function Get-Attribut([string]$Balise, [string]$Nom) {
    $m = [regex]::Match($Balise, $Nom + '="([^"]*)"')
    if ($m.Success) { return $m.Groups[1].Value }
    return ''
}

function Read-Exact($Flux, [byte[]]$Tampon, [int]$Nombre) {
    $lu = 0
    while ($lu -lt $Nombre) {
        $n = $Flux.Read($Tampon, $lu, $Nombre - $lu)
        if ($n -le 0) { return $lu }
        $lu += $n
    }
    return $lu
}

# Lit une archive .tar.gz et garde les articles qui parlent de prix de médicaments.
function Read-Archive([string]$Chemin, [string]$DateMini, [string]$DateArchive) {
    $res = @{ Articles = New-Object System.Collections.ArrayList; Sequences = @{}; Journaux = @{}; NbArticles = 0; Suspects = New-Object System.Collections.ArrayList }
    $utf8 = [Text.Encoding]::UTF8
    $entete = New-Object byte[] 512
    $vide = New-Object byte[] 65536
    $f = [IO.File]::OpenRead($Chemin)
    try {
        $gz = New-Object IO.Compression.GZipStream($f, [IO.Compression.CompressionMode]::Decompress)
        try {
            $fin = $false
            while ($true) {
                $n = Read-Exact $gz $entete 512
                if ($n -eq 0 -and $fin) { break }
                if ($n -lt 512) { throw 'archive incomplète' }
                if ($entete[0] -eq 0) { $fin = $true; continue }
                $nom = $utf8.GetString($entete, 0, 100).Split([char]0)[0]
                $octal = $utf8.GetString($entete, 124, 12).Trim([char]0, ' ')
                $taille = 0
                if ($octal -ne '') { $taille = [Convert]::ToInt32($octal, 8) }
                $bloc = [int]([Math]::Ceiling($taille / 512) * 512)
                $estArticle = $nom.Contains('JORFARTI') -and $nom.EndsWith('.xml')
                $estTexte = $nom.Contains('/texte/version/') -and $nom.EndsWith('.xml')
                if (-not ($estArticle -or $estTexte)) {
                    $reste = $bloc
                    while ($reste -gt 0) {
                        $k = Read-Exact $gz $vide ([Math]::Min($reste, 65536))
                        if ($k -le 0) { throw 'archive incomplète' }
                        $reste -= $k
                    }
                    continue
                }
                $donnees = New-Object byte[] ([Math]::Max($bloc, 1))
                if ((Read-Exact $gz $donnees $bloc) -lt $bloc) { throw 'archive incomplète' }
                $xml = $utf8.GetString($donnees, 0, $taille)
                if ($estTexte) {
                    if ($xml -match '<NOR>([^<]+)</NOR>') {
                        $nor = $Matches[1]
                        if ($xml -match '<NUM_SEQUENCE>(\d+)</NUM_SEQUENCE>') { $res.Sequences[$nor] = $Matches[1] }
                    }
                    continue
                }
                $res.NbArticles++
                $mt = $script:ReTexte.Match($xml)
                if (-not $mt.Success) { continue }
                $pub = Get-Attribut $mt.Value 'date_publi'
                if ([string]::CompareOrdinal($pub, $DateMini) -lt 0) { continue }
                $num = Get-Attribut $mt.Value 'num_parution_jo'
                if ($pub -eq $DateArchive -and $num -match '^\d+$') { $res.Journaux[$num] = $pub }
                $titre = $script:ReTitre.Match($xml).Groups[1].Value
                if ($script:ReUtile.IsMatch($titre)) {
                    $id = [regex]::Match($nom, 'JORFARTI(\d+)').Groups[1].Value
                    $cid = (Get-Attribut $mt.Value 'cid') -replace '^JORFTEXT0*', ''
                    [void]$res.Articles.Add(@{ id = $id; cid = $cid; nor = (Get-Attribut $mt.Value 'nor'); xml = $xml })
                }
                elseif ($script:ReSuspect.IsMatch($xml)) {
                    [void]$res.Suspects.Add(@{ cid = ((Get-Attribut $mt.Value 'cid') -replace '^JORFTEXT0*', ''); nor = (Get-Attribut $mt.Value 'nor'); date = $pub; titre = [Net.WebUtility]::HtmlDecode($titre) })
                }
            }
        }
        finally { $gz.Dispose() }
    }
    finally { $f.Dispose() }
    return $res
}

# ---------------------------------------------------------------------------- compréhension d'un texte
$script:MotifDate = '(\d{1,2})\s*(?:er)?\s+(janvier|f[ée]vrier|mars|avril|mai|juin|juillet|ao[uû]t|septembre|octobre|novembre|d[ée]cembre)\s+(\d{4})'
$script:ReCompter = New-Object Regex(('compter\s+du\s+' + $script:MotifDate), $opt)
$script:ReApplicable = New-Object Regex(('(?:applicables?|en\s+vigueur|application\s+est\s+fix[ée]e|tarifs?\s+unifi[ée]s?)\s+(?:au|le|[àa]\s+partir\s+du)\s+' + $script:MotifDate), $opt)
$script:ReJour = New-Object Regex('(?:compter\s+du|(?:effet|vigueur)\s+(?:le|au))\s+(\d{1,2}|[a-zà-ÿ-]+)\s*(?:er|e|[èe]me|i[èe]me)?\s*(?:jour\s+)?(?:suivant|de)\s+(?:la|sa)\s+(?:date\s+de\s+)?(?:la\s+|sa\s+)?publication', $opt)
$script:ReConclusion = New-Object Regex('^\W*(cette|la\s+pr[ée]sente)\s+d[ée]cision.*(vigueur|effet)|^\W*le\s+pr[ée]sent\s+(arr[êe]t[ée]|avis).*(vigueur|effet)|^\W*ces\s+(prix|tarifs|d[ée]cisions?).*(vigueur|effet)', $opt)
$script:Ordinaux = @{ 'lendemain' = 1; 'premier' = 1; 'deuxieme' = 2; 'troisieme' = 3; 'quatrieme' = 4; 'cinquieme' = 5; 'sixieme' = 6; 'septieme' = 7; 'huitieme' = 8; 'neuvieme' = 9; 'dixieme' = 10; 'onzieme' = 11; 'douzieme' = 12; 'treizieme' = 13; 'quatorzieme' = 14; 'quinzieme' = 15; 'seizieme' = 16; 'dix-septieme' = 17; 'dix-huitieme' = 18; 'dix-neuvieme' = 19; 'vingtieme' = 20; 'trentieme' = 30; 'soixantieme' = 60 }

function Get-DateEffet([string]$Texte, [string]$Publication) {
    foreach ($re in @($script:ReCompter, $script:ReApplicable)) {
        $m = $re.Match($Texte)
        if ($m.Success) {
            $mois = $script:Mois[(Get-SansAccent $m.Groups[2].Value).ToLowerInvariant()]
            return '{0:0000}-{1:00}-{2:00}' -f [int]$m.Groups[3].Value, $mois, [int]$m.Groups[1].Value
        }
    }
    $m = $script:ReJour.Match($Texte)
    if ($m.Success) {
        $o = (Get-SansAccent $m.Groups[1].Value).ToLowerInvariant(); $jours = 0
        if ($o -match '^\d+$') { $jours = [int]$o } elseif ($script:Ordinaux.ContainsKey($o)) { $jours = $script:Ordinaux[$o] }
        if ($jours) {
            return [datetime]::ParseExact($Publication, 'yyyy-MM-dd', $script:Inv).AddDays($jours).ToString('yyyy-MM-dd', $script:Inv)
        }
    }
    return ''
}

function Get-TexteNoeud($Noeud) {
    $t = [regex]::Replace($Noeud.InnerXml, '<br\s*/?>', ' ')
    $t = [Net.WebUtility]::HtmlDecode([regex]::Replace($t, '<[^>]+>', ''))
    return [regex]::Replace($t, '[\s\u00A0\u202F]+', ' ').Trim()
}

function Add-Blocs($Noeud, $Liste) {
    foreach ($k in $Noeud.ChildNodes) {
        if ($k.NodeType -eq [Xml.XmlNodeType]::Text) {
            $t = [regex]::Replace($k.Value, '\s+', ' ').Trim()
            if ($t) { [void]$Liste.Add(@{ genre = 'p'; texte = $t }) }
        }
        elseif ($k.NodeType -eq [Xml.XmlNodeType]::Element) {
            if ($k.Name -eq 'table') {
                $lignes = New-Object System.Collections.ArrayList
                foreach ($tr in $k.SelectNodes('.//tr')) {
                    $cellules = New-Object System.Collections.ArrayList
                    foreach ($c in $tr.ChildNodes) { if ($c.Name -eq 'td' -or $c.Name -eq 'th') { [void]$cellules.Add((Get-TexteNoeud $c)) } }
                    [void]$lignes.Add($cellules)
                }
                [void]$Liste.Add(@{ genre = 't'; lignes = $lignes; date = ''; apresLire = $false; auLieuDe = $false })
            }
            elseif ($k.SelectSingleNode('.//table')) { Add-Blocs $k $Liste }
            else {
                $t = Get-TexteNoeud $k
                if ($t) { [void]$Liste.Add(@{ genre = 'p'; texte = $t }) }
            }
        }
    }
}

function Get-RoleColonne([string]$Entete) {
    $h = Get-SansAccent $Entete
    if ($h -match '^(N\W*O?|CODE)\s*CIP') { return 'cip' }
    if ($h -match '^CODE\s*UCD') { return 'ucd' }
    if ($h -match "DATE D.EFFET") { return 'date' }
    if ($h -match '^PFHT') { return 'pfht' }
    if ($h -match '^PPTTC') { return 'ppttc' }
    if ($h -match '^TFR|TARIF\s*FORFAITAIRE') { return 'tfr' }
    if ($h -match 'PRIX\s*LIMITE') { return 'plv' }
    if ($h -match 'PRIX\s*DE\s*(VENTE|CESSION)') { return 'cession' }
    if ($h -match 'TARIF\s*DE\s*RESPONSABILITE') { return 'tr' }
    if ($h -match 'TARIF\s*UNIFIE') { return 'tu' }
    if ($h -match '^DENOMINATION') { return 'dci' }
    if ($h -match "^LIBELLE DE L.\s*UCD") { return 'libelleUcd' }
    if ($h -match '^(PRESENTATION|LIBELLE|SPECIALITES?\b)') { return 'nom' }
    if ($h -match 'LABORATOIRE') { return 'labo' }
    if ($h -match '^CONDITIONNEMENT') { return 'cond' }
    return ''
}

# Transforme tous les articles d'un texte en lignes de prix.
function ConvertFrom-Texte([string[]]$Fichiers, [string]$Sequence) {
    $t = @{ origine = 'archive'; cid = ''; nor = ''; date = ''; jorf = ''; seq = $Sequence; titre = ''; genre = ''; lignes = New-Object System.Collections.ArrayList; radiations = New-Object System.Collections.ArrayList; anomalies = New-Object System.Collections.ArrayList; dates = @{}; cible = ''; nouvelleDate = ''; corrections = New-Object System.Collections.ArrayList }
    $articles = New-Object System.Collections.ArrayList
    foreach ($fic in ($Fichiers | Sort-Object)) {
        $doc = New-Object Xml.XmlDocument
        $doc.XmlResolver = $null
        $doc.PreserveWhitespace = $true
        $doc.LoadXml([IO.File]::ReadAllText($fic, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF))
        $tx = $doc.SelectSingleNode('//CONTEXTE/TEXTE')
        $t.cid = $tx.GetAttribute('cid') -replace '^JORFTEXT0*', ''
        $t.nor = $tx.GetAttribute('nor'); $t.date = $tx.GetAttribute('date_publi'); $t.jorf = $tx.GetAttribute('num_parution_jo')
        $t.titre = Get-TexteNoeud $tx.SelectSingleNode('TITRE_TXT')
        $blocs = New-Object System.Collections.ArrayList
        $contenu = $doc.SelectSingleNode('//BLOC_TEXTUEL/CONTENU')
        if ($contenu) { Add-Blocs $contenu $blocs }
        [void]$articles.Add($blocs)
    }
    if ($t.titre -match '^\W*avis\s+(modificatif|modifiant|rectificatif)') { $t.genre = 'modificatif' }
    elseif ($t.titre -match 'radiation de la liste') { $t.genre = 'radiation' }
    elseif ($t.titre -match 'forfaitaires?\s+de\s+responsabilit') { $t.genre = 'tfr' }
    else { $t.genre = 'prix' }

    # Dates d'effet : la date qui précède un tableau, sinon la phrase de conclusion qui le suit,
    # sinon la date unique donnée ailleurs dans le même texte.
    foreach ($blocs in $articles) {
        $intro = ''; $consomme = $false; $attente = New-Object System.Collections.ArrayList; $lire = $false; $lieu = $false
        foreach ($b in $blocs) {
            if ($b.genre -eq 'p') {
                if ($t.genre -eq 'modificatif') {
                    $m = [regex]::Match($b.texte, 'NOR\s*:\s*([A-Z]{4}\d{7}[A-Z])')
                    if ($m.Success -and -not $t.cible) { $t.cible = $m.Groups[1].Value }
                    if ($b.texte -match "date\s+d.application\s+est\s+fix") { $t.nouvelleDate = Get-DateEffet $b.texte $t.date }
                    if ($b.texte -match 'au\s+lieu\s+de') { $lieu = $true; $lire = $false }
                    if ($b.texte -match '\blire\s*:') { $lire = $true; $lieu = $false }
                }
                $d = Get-DateEffet $b.texte $t.date
                if ($d) {
                    $t.dates[$d] = $true
                    if ($script:ReConclusion.IsMatch($b.texte)) { foreach ($x in $attente) { $x.date = $d }; $attente.Clear(); $intro = '' }
                    else { $intro = $d; $consomme = $false }
                }
                elseif ($consomme -and $b.texte.EndsWith(':') -and -not $lire) { $intro = '' }
            }
            else {
                $b.date = $intro; $b.apresLire = $lire; $b.auLieuDe = $lieu; $consomme = $true
                if (-not $intro) { [void]$attente.Add($b) }
            }
        }
    }
    $unique = ''
    if ($t.dates.Count -eq 1) { $unique = @($t.dates.Keys)[0] }

    if ($t.genre -eq 'tfr') { return $t }
    $parCle = @{}
    foreach ($blocs in $articles) {
        foreach ($b in $blocs) {
            if ($b.genre -ne 't' -or $b.auLieuDe -or $b.lignes.Count -lt 2) { continue }
            $dateTable = $b.date
            if (-not $dateTable) { $dateTable = $unique }
            $roles = @($b.lignes[0] | ForEach-Object { Get-RoleColonne $_ })
            $iCode = [Array]::IndexOf($roles, 'cip'); $typeCode = 'CIP'
            if ($iCode -lt 0) { $iCode = [Array]::IndexOf($roles, 'ucd'); $typeCode = 'UCD' }
            $aPrix = @($roles | Where-Object { $script:ChampsPrix -contains $_ }).Count -gt 0
            if ($iCode -lt 0 -and -not ($aPrix -and [Array]::IndexOf($roles, 'nom') -ge 0)) {
                [void]$t.anomalies.Add("Un tableau de ce texte n'a pas de colonne de code UCD ou CIP : ses prix ne peuvent pas être rapprochés.")
                continue
            }
            if (($roles -contains '') -and $t.genre -ne 'radiation') {
                [void]$t.anomalies.Add("Une colonne inconnue figure dans un tableau de ce texte : « " + $b.lignes[0][[Array]::IndexOf($roles, '')] + " ». Son contenu n'est pas repris.")
            }
            for ($i = 1; $i -lt $b.lignes.Count; $i++) {
                $cel = $b.lignes[$i]
                $code = ''
                if ($cel.Count -ne $roles.Count) {
                    [void]$t.anomalies.Add("Une ligne de tableau n'a pas le nombre de cellules attendu : « " + (($cel -join ' | ') -replace '^(.{0,120}).*$', '$1') + " ». Elle n'est pas reprise.")
                    continue
                }
                if ($iCode -ge 0) { $code = [regex]::Replace($cel[$iCode], '\D', '') }
                $l = [ordered]@{ id_texte = $t.cid; nor = $t.nor; date_jo = $t.date; num_jorf = $t.jorf; num_texte = $t.seq; titre = $t.titre; type_code = $typeCode; code = $code; nom = ''; labo = ''; dci = ''; date_effet = $dateTable; pfht = $null; ppttc = $null; tfr = $null; cession = $null; tr = $null; plv = $null; tu = $null; remarque = '' }
                if ($iCode -lt 0) { $l.type_code = '' }
                $complement = ''
                for ($c = 0; $c -lt $roles.Count; $c++) {
                    $v = $cel[$c]
                    switch ($roles[$c]) {
                        'nom' { $l.nom = $v }
                        'labo' { $l.labo = $v }
                        'dci' { $l.dci = $v }
                        'cond' { $complement = $v }
                        'date' {
                            if ($v -match '(\d\d)/(\d\d)/(\d{4})') { $l.date_effet = "$($Matches[3])-$($Matches[2])-$($Matches[1])" }
                            else { $l.date_effet = ''; [void]$t.anomalies.Add("La date d'effet du code $code est illisible : « $v ».") }
                        }
                        { $script:ChampsPrix -contains $_ } {
                            $prix = ConvertTo-Prix $v
                            if ($null -ne $prix) { $l[$_] = $prix }
                            elseif ($v -ne '') { [void]$t.anomalies.Add("Un prix du code $code est illisible : « $v ».") }
                        }
                    }
                }
                if ($iCode -ge 0 -and -not (Test-Code13 $code)) {
                    [void]$t.anomalies.Add("Le code « $($cel[$iCode]) » ($($l.nom)) n'a pas le format attendu ou sa clé de contrôle est fausse.")
                    if ($code.Length -ne 13) { continue }
                }
                if ($typeCode -eq 'CIP' -and $iCode -ge 0) {
                    $m = [regex]::Match($l.nom, '\s*\(laboratoires?\s+([^()]+)\)\s*$', 'IgnoreCase')
                    if ($m.Success) { $l.labo = $m.Groups[1].Value.Trim(); $l.nom = $l.nom.Substring(0, $m.Index).Trim() }
                }
                if ($iCode -lt 0 -and $complement) { $l.nom = "$($l.nom) ($complement)" }
                if ($t.genre -eq 'radiation') { [void]$t.radiations.Add($l); continue }
                if ($t.genre -eq 'modificatif') { [void]$t.corrections.Add($l); continue }
                if (-not $aPrix) { continue }
                # Un même texte peut donner deux prix du même code dans deux tableaux : ils sont réunis sur une ligne.
                $cle = "$code|$($l.date_effet)"
                if (-not $code) { $cle = "$($l.nom)|$($l.date_effet)" }
                if ($parCle.ContainsKey($cle)) {
                    $e = $parCle[$cle]
                    foreach ($ch in $script:ChampsPrix) {
                        if ($null -eq $l[$ch]) { continue }
                        if ($null -eq $e[$ch]) { $e[$ch] = $l[$ch] }
                        elseif ($e[$ch] -ne $l[$ch]) { [void]$t.anomalies.Add("Le code $code reçoit deux prix différents dans le même texte : $($e[$ch]) et $($l[$ch]).") }
                    }
                }
                else { $parCle[$cle] = $l; [void]$t.lignes.Add($l) }
            }
        }
    }
    return $t
}

function Get-TypePrix($l) {
    if ($l.type_code -eq '') { return 'Tarif unifié (décision du CEPS)' }
    if ($l.type_code -eq 'CIP') { return 'Prix de ville' }
    if ($null -ne $l.tr -and $null -ne $l.cession) { return 'Rétrocession et liste en sus' }
    if ($null -ne $l.tr) { return 'Liste en sus' }
    return 'Rétrocession'
}

# Applique les avis qui corrigent un avis précédent.
function Update-Corrections($Textes, $Lignes, $Radiations) {
    $avis = New-Object System.Collections.ArrayList
    foreach ($t in ($Textes | Where-Object { $_.genre -eq 'modificatif' } | Sort-Object { $_.date }, { $_.cid })) {
        $dateFr = Format-DateFr $t.date
        $touches = New-Object System.Collections.ArrayList
        $visees = @($Lignes | Where-Object { $_.nor -eq $t.cible })
        if ($t.nouvelleDate) {
            foreach ($l in $visees) {
                $l.date_effet = $t.nouvelleDate
                if (-not $l.remarque.Contains($t.nor)) { $l.remarque = ($l.remarque + " La date d'effet vient de l'avis modificatif publié au Journal officiel du $dateFr (NOR $($t.nor)).").Trim() }
                [void]$touches.Add($l)
            }
        }
        foreach ($c in $t.corrections) {
            foreach ($l in @($visees | Where-Object { $_.code -eq $c.code })) {
                $prixChange = $false
                foreach ($ch in $script:ChampsPrix) { if ($null -ne $c[$ch] -and $l[$ch] -ne $c[$ch]) { $l[$ch] = $c[$ch]; $prixChange = $true } }
                if ($prixChange) { $l.remarque = ($l.remarque + " Le prix a été rectifié par l'avis modificatif publié au Journal officiel du $dateFr (NOR $($t.nor)).").Trim() }
                elseif ($c.nom -and $l.nom -ne $c.nom) { $l.nom = $c.nom; $l.remarque = ($l.remarque + " Le libellé a été rectifié par l'avis modificatif publié au Journal officiel du $dateFr (NOR $($t.nor)).").Trim() }
                [void]$touches.Add($l)
            }
        }
        [void]$avis.Add(@{ texte = $t; touches = $touches; origineConnue = ($visees.Count -gt 0) })
    }
    return , $avis
}

# ---------------------------------------------------------------------------- lecture d'un classeur Excel
# Lit la première feuille qui contient, dans ses dix premières lignes, une ligne d'en-têtes conforme.
# Le test des en-têtes est soit une liste de colonnes obligatoires, soit un bloc de code qui reçoit les noms trouvés.
function Read-Xlsx([string]$Chemin, [string[]]$ColonnesObligatoires, $TestEntetes = $null) {
    $f = New-Object IO.FileStream($Chemin, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    try {
        $zip = New-Object IO.Compression.ZipArchive($f, [IO.Compression.ZipArchiveMode]::Read)
        $lire = {
            param($nom)
            $e = $zip.GetEntry($nom)
            if (-not $e) { return $null }
            $r = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
            try { $x = New-Object Xml.XmlDocument; $x.XmlResolver = $null; $x.PreserveWhitespace = $true; $x.LoadXml($r.ReadToEnd()); return $x } finally { $r.Dispose() }
        }
        $partagees = New-Object System.Collections.ArrayList
        $ss = & $lire 'xl/sharedStrings.xml'
        if ($ss) {
            foreach ($si in $ss.DocumentElement.ChildNodes) {
                if ($si.LocalName -ne 'si') { continue }
                $sb = New-Object Text.StringBuilder
                foreach ($k in $si.ChildNodes) {
                    if ($k.LocalName -eq 't') { [void]$sb.Append($k.InnerText) }
                    elseif ($k.LocalName -eq 'r') { foreach ($q in $k.ChildNodes) { if ($q.LocalName -eq 't') { [void]$sb.Append($q.InnerText) } } }
                }
                [void]$partagees.Add($sb.ToString())
            }
        }
        $wb = & $lire 'xl/workbook.xml'
        $rels = & $lire 'xl/_rels/workbook.xml.rels'
        $cibles = @{}
        foreach ($r in $rels.DocumentElement.ChildNodes) { if ($r.NodeType -eq 'Element') { $cibles[$r.GetAttribute('Id')] = $r.GetAttribute('Target') } }
        $entetes = $null; $resultat = New-Object System.Collections.ArrayList
        foreach ($s in $wb.GetElementsByTagName('sheet', $wb.DocumentElement.NamespaceURI)) {
            $cible = $cibles[$s.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')]
            if (-not $cible) { continue }
            if ($cible.StartsWith('/')) { $cible = $cible.TrimStart('/') } else { $cible = 'xl/' + $cible }
            $feuille = & $lire $cible
            if (-not $feuille) { continue }
            $rang = 0
            foreach ($row in $feuille.GetElementsByTagName('row', $feuille.DocumentElement.NamespaceURI)) {
                $rang++
                if ($null -eq $entetes -and $rang -gt 10) { break }
                $vals = @{}; $pos = 0
                foreach ($c in $row.ChildNodes) {
                    if ($c.LocalName -ne 'c') { continue }
                    $ref = $c.GetAttribute('r')
                    if ($ref) { $pos = 0; foreach ($ch in $ref.ToCharArray()) { if ([char]::IsLetter($ch)) { $pos = $pos * 26 + ([int]$ch - 64) } } } else { $pos++ }
                    $type = $c.GetAttribute('t'); $brut = ''
                    foreach ($k in $c.ChildNodes) { if ($k.LocalName -eq 'v' -or $k.LocalName -eq 'is') { $brut = $k.InnerText } }
                    if ($brut -eq '') { continue }
                    if ($type -eq 's') { $vals[$pos] = $partagees[[int]$brut] }
                    elseif ($type -eq '' -or $type -eq 'n') { $vals[$pos] = [decimal][double]::Parse($brut, [Globalization.NumberStyles]::Float, $script:Inv) }
                    else { $vals[$pos] = $brut }
                }
                if ($null -eq $entetes) {
                    $noms = @($vals.Values | ForEach-Object { ([string]$_).Trim() })
                    if ($TestEntetes) { $conforme = & $TestEntetes $noms } else { $conforme = @($ColonnesObligatoires | Where-Object { $noms -notcontains $_ }).Count -eq 0 }
                    if ($conforme) { $entetes = @{}; foreach ($k in $vals.Keys) { $entetes[$k] = ([string]$vals[$k]).Trim() } }
                    continue
                }
                if ($vals.Count -eq 0) { continue }
                $o = @{}
                foreach ($k in $entetes.Keys) { if ($vals.ContainsKey($k)) { $o[$entetes[$k]] = $vals[$k] } else { $o[$entetes[$k]] = $null } }
                [void]$resultat.Add($o)
            }
            if ($null -ne $entetes) { break }
        }
        if ($null -eq $entetes) {
            $quoi = 'les colonnes attendues'; if ($ColonnesObligatoires) { $quoi = 'ces colonnes : ' + ($ColonnesObligatoires -join ', ') }
            throw "Aucune feuille de $([IO.Path]::GetFileName($Chemin)) ne contient, dans ses dix premières lignes, $quoi."
        }
        return , $resultat
    }
    finally { $f.Dispose() }
}

# Lit un fichier .xlsx ou .csv, ou le plus récent d'un dossier.
function Read-Tableau([string]$Chemin, [string]$Quoi, [string[]]$Colonnes, $TestEntetes = $null) {
    if (Test-Path -LiteralPath $Chemin -PathType Container) {
        $c = @(Get-ChildItem -LiteralPath $Chemin -File | Where-Object { @('.xlsx', '.csv') -contains $_.Extension.ToLowerInvariant() -and -not $_.Name.StartsWith('~$') } | Sort-Object LastWriteTime -Descending)
        if ($c.Count -eq 0) { throw "$Quoi : aucun fichier .xlsx ou .csv dans le dossier $Chemin" }
        $Chemin = $c[0].FullName
    }
    if (-not (Test-Path -LiteralPath $Chemin)) { throw "$Quoi est introuvable : $Chemin" }
    $info = Get-Item -LiteralPath $Chemin
    if ($info.Extension -ieq '.xlsx') { $lignes = Read-Xlsx $Chemin $Colonnes $TestEntetes }
    elseif ($info.Extension -ieq '.csv') {
        $octets = [IO.File]::ReadAllBytes($Chemin)
        try { $texte = (New-Object Text.UTF8Encoding($false, $true)).GetString($octets) } catch {
            try { $enc = [Text.Encoding]::GetEncoding(1252) } catch { $enc = [Text.Encoding]::GetEncoding(28591) }
            $texte = $enc.GetString($octets)
        }
        $texte = $texte.TrimStart([char]0xFEFF)
        $sep = ';'
        if (($texte -split "`n", 2)[0] -notmatch ';') { $sep = "`t" }
        $lignes = New-Object System.Collections.ArrayList
        foreach ($r in ($texte | ConvertFrom-Csv -Delimiter $sep)) {
            $o = @{}
            foreach ($p in $r.PSObject.Properties) { $v = $p.Value; if ($v -eq '') { $v = $null }; $o[$p.Name.Trim()] = $v }
            [void]$lignes.Add($o)
        }
        $noms = @(); if ($lignes.Count) { $noms = @($lignes[0].Keys) }
        if ($TestEntetes) { $conforme = & $TestEntetes $noms } else { $conforme = @($Colonnes | Where-Object { $noms -notcontains $_ }).Count -eq 0 }
        if (-not $conforme) { throw "$Quoi ($($info.Name)) ne contient pas les colonnes attendues : $($Colonnes -join ', ')" }
    }
    else { throw "$Quoi : le format $($info.Extension) n'est pas pris en charge. Il faut un fichier .xlsx ou .csv." }
    return @{ Lignes = $lignes; Fichier = $info.Name; Date = $info.LastWriteTime }
}

# ---------------------------------------------------------------------------- PUHT de l'hôpital
# Le PUHT (prix unitaire hors taxes) est le prix payé par l'hôpital pour une unité : un comprimé, un flacon, une seringue.
function Get-NomSimple([string]$s) { return [regex]::Replace((Get-SansAccent $s), '[^A-Z0-9]+', ' ').Trim() }

function Select-ColonnePuht([string[]]$Noms, [string]$Voulue) {
    if ($Voulue) { return @($Noms | Where-Object { $_ -ieq $Voulue }) }
    $exact = @($Noms | Where-Object { (Get-NomSimple $_) -match '^(PUHT|PU HT|P U H T)$' })
    if ($exact.Count) { return $exact }
    return @($Noms | Where-Object { (Get-NomSimple $_) -match '\bPU ?HT\b|\bP U H T\b|PRIX UNITAIRE (HT|H T|HORS TAXES?)\b' })
}

function Select-ColonneLien([string[]]$Noms, [string]$Voulue) {
    # Rend @{ Fichier = colonne du fichier des PUHT ; Export = colonne de l'export à laquelle elle correspond }.
    $motifs = [ordered]@{ 'N° Pdt' = '^(N|NO|NUM|NUMERO) (DE )?(PDT|PRODUIT)$|^(PDT|ID PRODUIT)$'; 'Référence' = '^(REFERENCE|REF)( (PRODUIT|PDT|INTERNE))?$|^CODE (PRODUIT|PDT)$'; 'UCD 13' = '^(CODE )?UCD( ?13)?$'; 'CIP 13' = '^(CODE )?CIP( ?13)?$' }
    foreach ($cle in $motifs.Keys) {
        foreach ($n in $Noms) {
            if ($Voulue -and $n -ine $Voulue) { continue }
            if ((Get-NomSimple $n) -match $motifs[$cle]) { return @{ Fichier = $n; Export = $cle } }
        }
    }
    return $null
}

function Read-Puht($P, $Exp, [string]$Dossier) {
    $res = @{ Actif = $false; Prix = @{}; Lien = 'N° Pdt'; Fichier = '' }
    $chemin = ''; if ($P.ContainsKey('fichier_puht')) { $chemin = $P['fichier_puht'] }
    $colP = ''; if ($P.ContainsKey('colonne_puht')) { $colP = $P['colonne_puht'] }
    $colL = ''; if ($P.ContainsKey('colonne_lien_puht')) { $colL = $P['colonne_lien_puht'] }
    if ($chemin) {
        if (-not [IO.Path]::IsPathRooted($chemin)) { $chemin = Join-Path $Dossier $chemin }
        if ([IO.Path]::GetFileName($chemin) -ieq 'PUHT_fictif.xlsx' -and $Exp.Fichier -ine 'Export_fictif.xlsx') { throw 'Le réglage « fichier_puht » désigne encore le fichier inventé fourni pour les essais. Indiquez le vrai fichier des PUHT dans reglages.txt.' }
        $test = { param($noms) return (@(Select-ColonnePuht $noms $colP).Count -gt 0 -and $null -ne (Select-ColonneLien $noms $colL)) }
        $f = Read-Tableau $chemin 'Le fichier des PUHT' @('PUHT', 'N° Pdt (ou Référence, UCD 13, CIP 13)') $test
        $lignes = $f.Lignes; $res.Fichier = $f.Fichier
        $age = [int]((Get-Date) - $f.Date).TotalDays
        if ($age -gt [int]$P['age_maxi_export_jours']) { Add-Alerte "Le fichier des PUHT date de $age jours. Il faut peut-être en déposer un plus récent." }
    }
    else { $lignes = $Exp.Lignes; $res.Fichier = $Exp.Fichier }
    if ($lignes.Count -eq 0) { return $res }
    $noms = @($lignes[0].Keys)
    $prix = @(Select-ColonnePuht $noms $colP)
    if ($prix.Count -eq 0) { return $res }
    if ($prix.Count -gt 1) { throw "Plusieurs colonnes de $($res.Fichier) ressemblent à un PUHT : $($prix -join ', '). Indiquez la bonne dans le réglage « colonne_puht »." }
    $lien = @{ Fichier = 'N° Pdt'; Export = 'N° Pdt' }
    if ($chemin) { $lien = Select-ColonneLien $noms $colL }
    $res.Actif = $true; $res.Lien = $lien.Export
    foreach ($o in $lignes) {
        $k = ([string]$o[$lien.Fichier]).Trim()
        $v = $o[$prix[0]]
        if (-not $k -or $null -eq $v) { continue }
        if ($v -is [string]) { $v = ConvertTo-Prix $v }
        if ($null -eq $v -or $v -le 0) { continue }
        if (-not $res.Prix.ContainsKey($k)) { $res.Prix[$k] = New-Object System.Collections.ArrayList }
        if (-not $res.Prix[$k].Contains([decimal]$v)) { [void]$res.Prix[$k].Add([decimal]$v) }
    }
    return $res
}

# Nombre d'unités d'une boîte, lu dans le libellé du Journal officiel. Rend 0 quand le libellé ne permet pas de trancher.
function Get-NombreUnites([string]$Libelle) {
    $l = [regex]::Replace($Libelle, '\s+', ' ')
    if ($l -match 'B/\s*\d+\s*en distributeur') { return 0 }
    $solides = [regex]::Match($l, '(?<![\d,.x/])(\d+) (comprimés|gélules|capsules|pastilles|sachets|lyophilisats|films|suppositoires)\b', 'IgnoreCase')
    $m = [regex]::Match($l, '\bB/\s*(\d+)(?:\s*x\s*(\d+))?\b')
    if ($m.Success) {
        $n = [int]$m.Groups[1].Value
        if ($m.Groups[2].Success) { $n = $n * [int]$m.Groups[2].Value }
        if ($solides.Success) {
            $s = [int]$solides.Groups[1].Value
            if ($n -eq 1) { return $s }
            if ($s -ne $n) { return 0 }
        }
        return $n
    }
    $m = [regex]::Match($l, 'bo[iî]te de (\d+)\b', 'IgnoreCase')
    if ($m.Success) { return [int]$m.Groups[1].Value }
    if ($solides.Success) { return [int]$solides.Groups[1].Value }
    $m = [regex]::Match($l, ', (\d+) (flacons?|stylos?|seringues?|cartouches?|ampoules?|poches?)\b(?! de \d)', 'IgnoreCase')
    if ($m.Success) { return [int]$m.Groups[1].Value }
    return 0
}

# Prix du Journal officiel ramené à une unité, comparable au PUHT.
function Get-PrixUnite($l) {
    if ($l.type_code -eq 'UCD') {
        foreach ($ch in @('plv', 'cession', 'tr', 'tu')) { if ($null -ne $l[$ch]) { return @{ Prix = $l[$ch]; Unites = 1 } } }
        return @{ Prix = $null; Unites = 0 }
    }
    if ($l.type_code -eq 'CIP' -and $null -ne $l.pfht) {
        $n = Get-NombreUnites $l.nom
        if ($n -gt 0) { return @{ Prix = [Math]::Round([decimal]$l.pfht / $n, 6); Unites = $n } }
    }
    return @{ Prix = $null; Unites = 0 }
}

# Ajoute à chaque ligne du tableau le PUHT, le prix à l'unité et l'écart.
function Add-Comparaison($Rap, $Puht) {
    $n = @{ Comparees = 0; Inferieures = 0; SansPuht = 0; Plusieurs = 0; SansUnite = 0; Suspectes = 0 }
    foreach ($r in $Rap.Lignes) {
        $u = Get-PrixUnite $r.l
        $r.puht = $null; $r.unite = $u.Prix; $r.ecart = $null
        $notes = New-Object System.Collections.ArrayList; $v = @()
        $r.boite = $u.Unites
        if ($null -eq $u.Prix) { $n.SansUnite++; [void]$notes.Add("Le libellé du Journal officiel ne dit pas clairement combien d'unités contient la boîte : le prix d'une unité est à calculer à la main.") }
        elseif ($u.Unites -gt 1) { [void]$notes.Add("Le prix d'une unité est le PFHT divisé par $($u.Unites), le nombre d'unités de la boîte.") }
        if ($r.l.type_code -eq 'UCD' -and $null -ne $r.l.plv -and $null -ne $r.l.cession -and $r.l.plv -ne $r.l.cession) { [void]$notes.Add('Le prix de cession est différent du prix limite de vente : la comparaison utilise le prix limite de vente.') }
        if ($Puht.Actif) {
            $k = ([string]$r.e[$Puht.Lien]).Trim()
            if ($k -and $Puht.Prix.ContainsKey($k)) { $v = @($Puht.Prix[$k]) }
            if ($v.Count -eq 0) { $n.SansPuht++; [void]$notes.Add('Aucun PUHT supérieur à zéro n''a été trouvé pour cette référence.') }
            elseif ($v.Count -gt 1) { $n.Plusieurs++; [void]$notes.Add("Le fichier des PUHT donne plusieurs prix pour cette référence ($((@($v | Sort-Object | ForEach-Object { ([decimal]$_).ToString('0.####', $script:Fr) }) -join ' € ; ')) €) : le programme n'en choisit aucun.") }
            else {
                $r.puht = $v[0]
                if ($null -ne $r.unite) {
                    $n.Comparees++
                    $r.ecart = $r.unite / $r.puht - 1
                    # En dessous de 0,05 %, l'écart vient des arrondis.
                    if ($r.ecart -lt -0.0005) { $n.Inferieures++ }
                    if ($r.puht -ge 3 * $r.unite) {
                        $n.Suspectes++
                        $t = "Le PUHT vaut au moins trois fois le prix du Journal officiel : les deux prix ne portent peut-être pas sur la même quantité."
                        if ($u.Unites -gt 1 -and [Math]::Abs($r.puht / $r.l.pfht - 1) -le 0.3) { $t += ' Le PUHT est proche du prix de la boîte entière.' }
                        [void]$notes.Add($t)
                    }
                }
            }
        }
        if ($notes.Count) { $r.rem = (@($notes) + @($r.rem) -join ' ').Trim() }
        # Phrase simple, pour la feuille « En clair » et pour la fenêtre du programme.
        $r.sens = 'inconnu'
        if (-not $Puht.Actif) { $r.phrase = "Prix payé inconnu : le fichier des prix payés n'est pas indiqué." }
        elseif ($v.Count -eq 0) { $r.phrase = 'Comparaison impossible : aucun prix payé trouvé pour ce produit.' }
        elseif ($v.Count -gt 1) { $r.phrase = 'Comparaison impossible : plusieurs prix payés différents pour ce produit.' }
        elseif ($null -eq $r.ecart) { $r.phrase = "Comparaison impossible : le nombre d'unités de la boîte n'est pas clair." }
        elseif ($r.puht -ge 3 * $r.unite) { $r.sens = 'verifier'; $r.phrase = 'À vérifier : le prix payé est au moins trois fois plus haut que le nouveau prix. Il porte peut-être sur une autre quantité.' }
        elseif ([Math]::Abs($r.ecart) -le 0.0005) { $r.sens = 'egal'; $r.phrase = "Même prix que celui payé." }
        elseif ($r.ecart -ge 1) { $r.sens = 'haut'; $r.phrase = "$((1 + $r.ecart).ToString('0.#', $script:Fr)) fois le prix payé." }
        else {
            $a = [Math]::Abs(100 * $r.ecart); $f = '0.#'; if ($a -ge 10) { $f = '0' }
            $mot = 'haut'; if ($r.ecart -lt 0) { $mot = 'bas' }
            $r.sens = $mot; $r.phrase = "$($a.ToString($f, $script:Fr)) % plus $mot que le prix payé."
        }
    }
    return $n
}

# ---------------------------------------------------------------------------- écriture d'un classeur Excel
# Styles : 0 défaut, 1 en-tête du modèle, 2 en-tête ajouté, 3 texte avec retour à la ligne, 4 texte, 5 texte brut,
#          6 prix à 2 décimales, 7 prix à 3 décimales, 8 date, 9 lien, 10 nombre. 11 à 18 : mêmes styles que 3 à 10 sur fond vert.
#          19 titre, 20 libellé en gras, 21 paragraphe, 22 prix à 4 décimales, 23 écart en pourcentage (24 et 25 sur fond vert).
function Get-StylesXml {
    $xf = New-Object Text.StringBuilder
    $def = @(
        @(0, 0, 0, 0, ''), @(0, 2, 2, 1, 'c'), @(0, 2, 3, 1, 'c'),
        @(0, 0, 0, 1, 'w'), @(0, 0, 0, 1, 't'), @(49, 0, 0, 1, 't'), @(4, 0, 0, 1, 't'), @(165, 0, 0, 1, 't'), @(164, 0, 0, 1, 't'), @(0, 3, 0, 1, 't'), @(0, 0, 0, 1, 't'),
        @(0, 0, 4, 1, 'w'), @(0, 0, 4, 1, 't'), @(49, 0, 4, 1, 't'), @(4, 0, 4, 1, 't'), @(165, 0, 4, 1, 't'), @(164, 0, 4, 1, 't'), @(0, 3, 4, 1, 't'), @(0, 0, 4, 1, 't'),
        @(0, 4, 0, 0, 'w'), @(0, 1, 0, 0, 'w'), @(0, 0, 0, 0, 'w'),
        @(166, 0, 0, 1, 't'), @(167, 1, 0, 1, 't'), @(166, 0, 4, 1, 't'), @(167, 1, 4, 1, 't'))
    foreach ($d in $def) {
        $al = switch ($d[4]) { 'c' { '<alignment horizontal="center" vertical="center" wrapText="1"/>' } 'w' { '<alignment vertical="top" wrapText="1"/>' } 't' { '<alignment vertical="top"/>' } default { '' } }
        [void]$xf.Append("<xf numFmtId=""$($d[0])"" fontId=""$($d[1])"" fillId=""$($d[2])"" borderId=""$($d[3])"" xfId=""0"" applyNumberFormat=""1"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1"">$al</xf>")
    }
    $b = '<color rgb="FFBFBFBF"/>'
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="4"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="#,##0.000"/><numFmt numFmtId="166" formatCode="#,##0.0000"/><numFmt numFmtId="167" formatCode="+0.0%;-0.0%;0.0%"/></numFmts>' +
    '<fonts count="5"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><u/><sz val="10"/><color rgb="FF0563C1"/><name val="Arial"/></font><font><b/><sz val="14"/><name val="Arial"/></font></fonts>' +
    '<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3864"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF2E75B6"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE2EFDA"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    "<borders count=""2""><border><left/><right/><top/><bottom/><diagonal/></border><border><left style=""thin"">$b</left><right style=""thin"">$b</right><top style=""thin"">$b</top><bottom style=""thin"">$b</bottom><diagonal/></border></borders>" +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    "<cellXfs count=""$($def.Count)"">$($xf.ToString())</cellXfs><cellStyles count=""1""><cellStyle name=""Normal"" xfId=""0"" builtinId=""0""/></cellStyles><dxfs count=""1""><dxf><font><color rgb=""FF9C2A00""/></font><fill><patternFill patternType=""solid""><fgColor rgb=""FFF8CBAD""/><bgColor rgb=""FFF8CBAD""/></patternFill></fill></dxf></dxfs></styleSheet>"
}

function Get-LettreColonne([int]$n) {
    $s = ''
    while ($n -gt 0) { $r = ($n - 1) % 26; $s = [string][char](65 + $r) + $s; $n = [int][Math]::Floor(($n - 1) / 26) }
    return $s
}

function ConvertTo-XmlTexte([string]$s) {
    return [Security.SecurityElement]::Escape([regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F]', ''))
}

# Une feuille : @{ Nom; Largeurs; NbModele; Entetes; Lignes; Colonnes; Fige }.
# Chaque ligne : @{ Vals; Styles; Lien; Vert; Hauteur }.
function Get-FeuilleXml($F) {
    $sb = New-Object Text.StringBuilder
    $liens = New-Object System.Collections.ArrayList
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0">')
    if ($F.Entetes.Count) {
        if ($F.Fige -gt 0) { $cel = (Get-LettreColonne ($F.Fige + 1)) + '2'; [void]$sb.Append("<pane xSplit=""$($F.Fige)"" ySplit=""1"" topLeftCell=""$cel"" activePane=""bottomRight"" state=""frozen""/>") }
        else { [void]$sb.Append('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>') }
    }
    [void]$sb.Append('</sheetView></sheetViews><cols>')
    for ($i = 0; $i -lt $F.Largeurs.Count; $i++) { [void]$sb.Append("<col min=""$($i+1)"" max=""$($i+1)"" width=""$($F.Largeurs[$i])"" customWidth=""1""/>") }
    [void]$sb.Append('</cols><sheetData>')
    $n = 0
    if ($F.Entetes.Count) {
        $n = 1
        [void]$sb.Append('<row r="1" ht="54" customHeight="1">')
        for ($i = 0; $i -lt $F.Entetes.Count; $i++) {
            $st = 2; if ($i -lt $F.NbModele) { $st = 1 }
            [void]$sb.Append("<c r=""$(Get-LettreColonne ($i+1))1"" s=""$st"" t=""inlineStr""><is><t xml:space=""preserve"">$(ConvertTo-XmlTexte $F.Entetes[$i])</t></is></c>")
        }
        [void]$sb.Append('</row>')
    }
    foreach ($l in $F.Lignes) {
        $n++
        [void]$sb.Append("<row r=""$n"" ht=""$(([double]$l.Hauteur).ToString($script:Inv))"" customHeight=""1"">")
        for ($i = 0; $i -lt $l.Vals.Count; $i++) {
            $v = $l.Vals[$i]; $st = $l.Styles[$i]
            if ($l.Vert -and $st -ge 3 -and $st -le 10) { $st += 8 } elseif ($l.Vert -and $st -ge 22 -and $st -le 23) { $st += 2 }
            $ref = (Get-LettreColonne ($i + 1)) + $n
            if ($v -is [hashtable]) {
                # Formule Excel, avec son résultat déjà calculé.
                $fx = ConvertTo-XmlTexte ($v.formule.Replace('{n}', [string]$n))
                if ($null -eq $v.valeur) { [void]$sb.Append("<c r=""$ref"" s=""$st"" t=""str""><f>$fx</f><v></v></c>") }
                else { [void]$sb.Append("<c r=""$ref"" s=""$st""><f>$fx</f><v>$(([decimal]$v.valeur).ToString($script:Inv))</v></c>") }
                continue
            }
            if ($null -eq $v -or ($v -is [string] -and $v -eq '')) { [void]$sb.Append("<c r=""$ref"" s=""$st""/>") }
            elseif ($v -is [datetime]) { [void]$sb.Append("<c r=""$ref"" s=""$st""><v>$([int]($v.Date - [datetime]'1899-12-30').TotalDays)</v></c>") }
            elseif ($v -is [decimal] -or $v -is [int] -or $v -is [double]) { [void]$sb.Append("<c r=""$ref"" s=""$st""><v>$(([decimal]$v).ToString($script:Inv))</v></c>") }
            else {
                [void]$sb.Append("<c r=""$ref"" s=""$st"" t=""inlineStr""><is><t xml:space=""preserve"">$(ConvertTo-XmlTexte ([string]$v))</t></is></c>")
                if ($l.Styles[$i] -eq 9 -and $l.Lien) { [void]$liens.Add(@($ref, $l.Lien)) }
            }
        }
        [void]$sb.Append('</row>')
    }
    [void]$sb.Append('</sheetData>')
    if ($F.Entetes.Count) { [void]$sb.Append("<autoFilter ref=""A1:$(Get-LettreColonne $F.Entetes.Count)$([Math]::Max($n, 1))""/>") }
    if ($F.ContainsKey('Alerte') -and $n -gt 1) { [void]$sb.Append("<conditionalFormatting sqref=""$($F.Alerte)2:$($F.Alerte)$n""><cfRule type=""cellIs"" dxfId=""0"" priority=""1"" operator=""lessThan""><formula>-0.0005</formula></cfRule></conditionalFormatting>") }
    $rel = New-Object Text.StringBuilder
    if ($liens.Count) {
        [void]$sb.Append('<hyperlinks>')
        [void]$rel.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
        $k = 0
        foreach ($x in $liens) {
            $k++
            [void]$sb.Append("<hyperlink ref=""$($x[0])"" r:id=""rId$k""/>")
            [void]$rel.Append("<Relationship Id=""rId$k"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"" Target=""$(ConvertTo-XmlTexte $x[1])"" TargetMode=""External""/>")
        }
        [void]$sb.Append('</hyperlinks>'); [void]$rel.Append('</Relationships>')
    }
    [void]$sb.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>')
    return @{ Xml = $sb.ToString(); Rels = $rel.ToString() }
}

function Save-Classeur([string]$Chemin, $Feuilles) {
    $tmp = $Chemin + '.tmp'
    if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
    $f = [IO.File]::Create($tmp)
    try {
        $zip = New-Object IO.Compression.ZipArchive($f, [IO.Compression.ZipArchiveMode]::Create)
        try {
            $ajouter = {
                param($nom, $contenu)
                $e = $zip.CreateEntry($nom)
                $w = New-Object IO.StreamWriter($e.Open(), (New-Object Text.UTF8Encoding($false)))
                try { $w.Write($contenu) } finally { $w.Dispose() }
            }
            $ns = 'http://schemas.openxmlformats.org'
            $ct = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><Types xmlns=""$ns/package/2006/content-types""><Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/><Default Extension=""xml"" ContentType=""application/xml""/><Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/><Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>"
            $wbs = ''; $rel = ''; $noms = ''
            for ($i = 1; $i -le $Feuilles.Count; $i++) {
                $fe = $Feuilles[$i - 1]
                $ct += "<Override PartName=""/xl/worksheets/sheet$i.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>"
                $wbs += "<sheet name=""$(ConvertTo-XmlTexte $fe.Nom)"" sheetId=""$i"" r:id=""rId$i""/>"
                $rel += "<Relationship Id=""rId$i"" Type=""$ns/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet$i.xml""/>"
                if ($fe.Entetes.Count) {
                    $q = "'" + $fe.Nom.Replace("'", "''") + "'"
                    $noms += "<definedName name=""_xlnm._FilterDatabase"" localSheetId=""$($i-1)"" hidden=""1"">$(ConvertTo-XmlTexte $q)!`$A`$1:`$$(Get-LettreColonne $fe.Entetes.Count)`$$([Math]::Max($fe.Lignes.Count + 1, 1))</definedName>"
                }
            }
            $j = $Feuilles.Count + 1
            & $ajouter '[Content_Types].xml' ($ct + '</Types>')
            & $ajouter '_rels/.rels' "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><Relationships xmlns=""$ns/package/2006/relationships""><Relationship Id=""rId1"" Type=""$ns/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/></Relationships>"
            & $ajouter 'xl/workbook.xml' "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><workbook xmlns=""$ns/spreadsheetml/2006/main"" xmlns:r=""$ns/officeDocument/2006/relationships""><bookViews><workbookView xWindow=""0"" yWindow=""0"" windowWidth=""28800"" windowHeight=""15000"" activeTab=""0""/></bookViews><sheets>$wbs</sheets><definedNames>$noms</definedNames></workbook>"
            & $ajouter 'xl/_rels/workbook.xml.rels' "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><Relationships xmlns=""$ns/package/2006/relationships"">$rel<Relationship Id=""rId$j"" Type=""$ns/officeDocument/2006/relationships/styles"" Target=""styles.xml""/></Relationships>"
            & $ajouter 'xl/styles.xml' (Get-StylesXml)
            for ($i = 1; $i -le $Feuilles.Count; $i++) {
                $x = Get-FeuilleXml $Feuilles[$i - 1]
                & $ajouter "xl/worksheets/sheet$i.xml" $x.Xml
                if ($x.Rels) { & $ajouter "xl/worksheets/_rels/sheet$i.xml.rels" $x.Rels }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $f.Dispose() }
    # Si le classeur est ouvert dans Excel, le résultat est enregistré à côté sous un autre nom.
    try {
        if (Test-Path -LiteralPath $Chemin) { Remove-Item -LiteralPath $Chemin -Force }
        Move-Item -LiteralPath $tmp -Destination $Chemin
        return $Chemin
    }
    catch {
        $autre = $Chemin -replace '\.xlsx$', ('_{0:yyyy-MM-dd_HHmmss}.xlsx' -f (Get-Date))
        Move-Item -LiteralPath $tmp -Destination $autre
        Add-Alerte "Le classeur $([IO.Path]::GetFileName($Chemin)) était ouvert. Le nouveau résultat est enregistré sous le nom $([IO.Path]::GetFileName($autre))."
        return $autre
    }
}

function Get-Hauteur($Couples) {
    $n = 1
    foreach ($c in $Couples) { $k = [int][Math]::Ceiling(([string]$c[0]).Length / [double]$c[1]); if ($k -gt $n) { $n = $k } }
    return [Math]::Min(400, [Math]::Max(15, 13 * $n + 2))
}

function ConvertTo-DateCellule([string]$iso) {
    if ($iso -match '^\d{4}-\d\d-\d\d$') { return [datetime]::ParseExact($iso, 'yyyy-MM-dd', $script:Inv) }
    return $null
}

# ---------------------------------------------------------------------------- étapes du relevé
function Update-Textes($P, [string]$Donnees, [string]$ArchiveMaxi, [bool]$MatinSeulement) {
    $dossierTextes = Join-Path $Donnees 'textes'; New-Dossier $dossierTextes
    $dossierTmp = Join-Path $Donnees 'telechargement'; New-Dossier $dossierTmp
    $ficLues = Join-Path $Donnees 'archives_lues.csv'; $ficJournaux = Join-Path $Donnees 'journaux_lus.csv'
    $ficSeq = Join-Path $Donnees 'numeros_de_texte.csv'; $ficSuspects = Join-Path $Donnees 'textes_non_reconnus.csv'
    $lues = New-Object System.Collections.ArrayList; $dejaLues = @{}
    if (Test-Path -LiteralPath $ficLues) { foreach ($x in (Import-Csv -LiteralPath $ficLues -Delimiter ';' -Encoding UTF8)) { [void]$lues.Add($x); $dejaLues[$x.archive] = $true } }
    $journaux = @{}; if (Test-Path -LiteralPath $ficJournaux) { foreach ($x in (Import-Csv -LiteralPath $ficJournaux -Delimiter ';' -Encoding UTF8)) { $journaux["$($x.annee)-$($x.numero)"] = $x.date } }
    $seq = @{}; if (Test-Path -LiteralPath $ficSeq) { foreach ($x in (Import-Csv -LiteralPath $ficSeq -Delimiter ';' -Encoding UTF8)) { $seq[$x.nor] = $x.numero } }
    $suspects = @{}; if (Test-Path -LiteralPath $ficSuspects) { foreach ($x in (Import-Csv -LiteralPath $ficSuspects -Delimiter ';' -Encoding UTF8)) { $suspects[$x.id_texte] = $x } }

    Set-Avancement 2 'Connexion au site du Journal officiel'
    $noms = Get-ListeArchives $P['adresse_archives']
    $aLire = @($noms | Where-Object { -not $dejaLues.ContainsKey($_) })
    if ($ArchiveMaxi) { $aLire = @($aLire | Where-Object { [string]::CompareOrdinal($_, $ArchiveMaxi) -le 0 }) }
    if ($MatinSeulement) { $aLire = @($aLire | Where-Object { [int]$_.Substring(14, 2) -lt 12 }) }
    Write-Journal "$($noms.Count) archives sur le site, dont $($aLire.Count) à lire."
    $i = 0
    foreach ($nom in $aLire) {
        $i++
        $jourLu = [datetime]::ParseExact($nom.Substring(5, 8), 'yyyyMMdd', $script:Inv).ToString('d MMMM', $script:Fr)
        Set-Avancement ([int](5 + 70 * ($i - 1) / $aLire.Count)) "Lecture des publications du $jourLu ($i sur $($aLire.Count))"
        $fic = Join-Path $dossierTmp $nom
        try {
            $adresse = $P['adresse_archives'].TrimEnd('/') + '/' + $nom
            Invoke-AvecReprise { (New-ClientWeb).DownloadFile($adresse, $fic) } "L'archive $nom n'a pas pu être téléchargée"
            $jour = $nom.Substring(5, 4) + '-' + $nom.Substring(9, 2) + '-' + $nom.Substring(11, 2)
            $a = Read-Archive $fic $P['lire_depuis'] $jour
            foreach ($art in $a.Articles) { [IO.File]::WriteAllText((Join-Path $dossierTextes "$($art.cid)_$($art.id).xml"), $art.xml, (New-Object Text.UTF8Encoding($false))) }
            foreach ($art in $a.Articles) { if ($a.Sequences.ContainsKey($art.nor)) { $seq[$art.nor] = $a.Sequences[$art.nor] } }
            foreach ($k in $a.Journaux.Keys) { $journaux["$($a.Journaux[$k].Substring(0,4))-$k"] = $a.Journaux[$k] }
            foreach ($s in $a.Suspects) { $suspects[$s.cid] = [pscustomobject]@{ id_texte = $s.cid; nor = $s.nor; date_jo = $s.date; titre = $s.titre } }
            [void]$lues.Add([pscustomobject]@{ archive = $nom; lue_le = (Get-Date).ToString('yyyy-MM-dd HH:mm', $script:Inv); articles = $a.NbArticles; retenus = $a.Articles.Count })
            Write-Journal ("  {0}/{1}  {2} : {3} articles, dont {4} sur les prix de médicaments" -f $i, $aLire.Count, $nom, $a.NbArticles, $a.Articles.Count)
        }
        catch { Add-Alerte "L'archive $nom n'a pas été lue ($($_.Exception.Message)). Elle sera reprise au prochain passage." }
        finally { if (Test-Path -LiteralPath $fic) { Remove-Item -LiteralPath $fic -Force } }
        if ($i % 10 -eq 0 -or $i -eq $aLire.Count) {
            if ($lues.Count) { Save-Csv $lues $ficLues }
            if ($seq.Count) { Save-Csv @($seq.Keys | Sort-Object | ForEach-Object { [pscustomobject]@{ nor = $_; numero = $seq[$_] } }) $ficSeq }
            if ($journaux.Count) { Save-Csv @($journaux.Keys | Sort-Object | ForEach-Object { [pscustomobject]@{ annee = $_.Substring(0, 4); numero = $_.Substring(5); date = $journaux[$_] } }) $ficJournaux }
            if ($suspects.Count) { Save-Csv @($suspects.Values) $ficSuspects }
        }
    }
    # Contrôle de continuité : les numéros du Journal officiel se suivent, un numéro absent signale un oubli.
    $manquants = New-Object System.Collections.ArrayList
    foreach ($g in ($journaux.Keys | Group-Object { $_.Substring(0, 4) })) {
        # Seuls les numéros parus depuis un mois sont contrôlés, pour ne pas répéter une ancienne alerte sans fin.
        $limite = (Get-Date).AddDays(-31).ToString('yyyy-MM-dd', $script:Inv)
        $nums = @($g.Group | Where-Object { [string]::CompareOrdinal($journaux[$_], $limite) -ge 0 } | ForEach-Object { [int]$_.Substring(5) } | Sort-Object)
        if ($nums.Count -eq 0) { continue }
        for ($k = $nums[0]; $k -le $nums[$nums.Count - 1]; $k++) { if ($nums -notcontains $k) { [void]$manquants.Add("n° $k de $($g.Name)") } }
    }
    if ($manquants.Count) { Add-Alerte "Ces numéros du Journal officiel n'ont pas été vus dans les archives : $($manquants -join ', ')." }
    $dernier = ''; $debutLu = ''
    if ($journaux.Count) { $tries = @($journaux.Values | Sort-Object); $debutLu = $tries[0]; $dernier = $tries[$tries.Count - 1] }
    return @{ Sequences = $seq; Suspects = @($suspects.Values); Premier = $debutLu; Dernier = $dernier; Nouvelles = $aLire.Count }
}

function Get-BasePrix([string]$Donnees, $Sequences, [string]$BaseInitiale) {
    $lignes = New-Object System.Collections.ArrayList; $rad = New-Object System.Collections.ArrayList; $textes = New-Object System.Collections.ArrayList
    $dossierTextes = Join-Path $Donnees 'textes'
    $vus = @{}
    if (Test-Path -LiteralPath $dossierTextes) {
        foreach ($g in (Get-ChildItem -LiteralPath $dossierTextes -Filter '*.xml' | Group-Object { $_.Name.Split('_')[0] })) {
            $fichiers = @($g.Group | ForEach-Object { $_.FullName })
            try {
                $nor = [regex]::Match([IO.File]::ReadAllText($fichiers[0], [Text.Encoding]::UTF8), ' nor="([^"]*)"').Groups[1].Value
                $s = ''; if ($Sequences.ContainsKey($nor)) { $s = $Sequences[$nor] }
                $t = ConvertFrom-Texte $fichiers $s
                [void]$textes.Add($t); $vus[$t.nor] = $true
                foreach ($l in $t.lignes) { [void]$lignes.Add($l) }
                foreach ($l in $t.radiations) { [void]$rad.Add($l) }
            }
            catch { Add-Alerte "Le texte n° $($g.Name) n'a pas pu être compris : $($_.Exception.Message)" }
        }
    }
    # Base de départ : textes parus avant la première archive disponible en ligne.
    if ($BaseInitiale -and (Test-Path -LiteralPath $BaseInitiale)) {
        $par = @{}
        foreach ($x in (Import-Csv -LiteralPath $BaseInitiale -Delimiter ';' -Encoding UTF8)) {
            if ($vus.ContainsKey($x.nor)) { continue }
            $l = [ordered]@{ id_texte = $x.id_texte; nor = $x.nor; date_jo = $x.date_jo; num_jorf = $x.num_jorf; num_texte = $x.num_texte; titre = $x.titre; type_code = $x.type_code; code = $x.code; nom = $x.nom; labo = $x.labo; dci = ''; date_effet = $x.date_effet; pfht = $null; ppttc = $null; tfr = $null; cession = $null; tr = $null; plv = $null; tu = $null; remarque = $x.remarque }
            foreach ($ch in $script:ChampsPrix) { if ($x.$ch) { $l[$ch] = [decimal]::Parse($x.$ch, $script:Inv) } }
            [void]$lignes.Add($l)
            if (-not $par.ContainsKey($x.nor)) { $par[$x.nor] = @{ origine = 'base'; cid = $x.id_texte; nor = $x.nor; date = $x.date_jo; jorf = $x.num_jorf; seq = $x.num_texte; titre = $x.titre; genre = 'prix'; lignes = New-Object System.Collections.ArrayList; radiations = @(); anomalies = @(); cible = ''; nouvelleDate = ''; corrections = @(); dates = @{} }; [void]$textes.Add($par[$x.nor]) }
            [void]$par[$x.nor].lignes.Add($l)
        }
    }
    $avis = Update-Corrections $textes $lignes $rad
    # Même code et même date dans deux textes : le texte le plus récent l'emporte.
    $remplacees = New-Object System.Collections.ArrayList
    $dernier = @{}
    foreach ($l in ($lignes | Sort-Object { $_.date_jo }, { [int]('0' + $_.num_texte) })) {
        if (-not $l.code -or -not $l.date_effet) { continue }
        $k = "$($l.code)|$($l.date_effet)"
        if ($dernier.ContainsKey($k)) {
            $a = $dernier[$k]
            [void]$remplacees.Add($a)
            $l.remarque = ($l.remarque + " Ce prix remplace celui publié au Journal officiel du $(Format-DateFr $a.date_jo) (NOR $($a.nor)) pour la même date d'effet.").Trim()
        }
        $dernier[$k] = $l
    }
    $exclues = @{}; foreach ($r in $remplacees) { $exclues["$($r.nor)|$($r.code)|$($r.date_effet)"] = $true }
    $actives = @($lignes | Where-Object { -not $exclues.ContainsKey("$($_.nor)|$($_.code)|$($_.date_effet)") })
    return @{ Lignes = $actives; Remplacees = $remplacees; Radiations = $rad; Textes = $textes; Avis = $avis }
}

function Get-Dosage([string]$NomSansAccent) {
    $m = [regex]::Match($NomSansAccent, '(\d[\d ]*(?:[.,]\d+)?)\s*(MICROGRAMMES?|MCG|µG|ΜG|MG|G|UI|UNITES|U|MBQ|GBQ|MMOL|%)(?![A-Z])')
    if (-not $m.Success) { return '' }
    $u = $m.Groups[2].Value
    if ($u -match '^(MICROGRAMMES?|MCG|.G)$' -and $u -ne 'MG') { $u = 'MCG' }
    if ($u -match '^(U|UNITES)$') { $u = 'UI' }
    return (($m.Groups[1].Value -replace ' ', '') -replace ',', '.') + $u
}

function Join-Export($Base, $Export, [string]$Depuis) {
    $ucd = @{}; $cip = @{}; $sansCode = 0
    foreach ($e in $Export) {
        $u = ([string]$e['UCD 13']).Trim(); $c = ([string]$e['CIP 13']).Trim(); $ok = $false
        if ($u -match '^\d{13}$') { if (-not $ucd.ContainsKey($u)) { $ucd[$u] = New-Object System.Collections.ArrayList }; [void]$ucd[$u].Add($e); $ok = $true }
        if ($c -match '^\d{13}$') { if (-not $cip.ContainsKey($c)) { $cip[$c] = New-Object System.Collections.ArrayList }; [void]$cip[$c].Add($e); $ok = $true }
        if (-not $ok) { $sansCode++ }
    }
    $chercher = {
        param($l)
        if ($l.type_code -eq 'UCD' -and $ucd.ContainsKey($l.code)) { return , $ucd[$l.code] }
        if ($l.type_code -eq 'CIP' -and $cip.ContainsKey($l.code)) { return , $cip[$l.code] }
        return , @()
    }
    $res = New-Object System.Collections.ArrayList; $parRef = @{}; $aVerifier = New-Object System.Collections.ArrayList; $restantes = New-Object System.Collections.ArrayList
    foreach ($l in $Base.Lignes) {
        $trouves = & $chercher $l
        if (-not $l.date_effet) {
            foreach ($e in $trouves) { [void]$aVerifier.Add(@{ e = $e; l = $l; pourquoi = "Le Journal officiel publie un prix pour cette référence, mais le programme n'a trouvé aucune date d'effet dans le texte. La date est à lire dans le texte lui-même." }) }
            continue
        }
        if ([string]::CompareOrdinal($l.date_effet, $Depuis) -lt 0) { continue }
        if ($trouves.Count -eq 0) { [void]$restantes.Add($l); continue }
        foreach ($e in $trouves) {
            $r = @{ e = $e; l = $l; puht = $null; unite = $null; ecart = $null; boite = 0; phrase = ''; sens = ''; autres = @($trouves | Where-Object { $_['N° Pdt'] -ne $e['N° Pdt'] } | ForEach-Object { [string]$_['Référence'] }); rem = '' }
            [void]$res.Add($r)
            $k = [string]$e['N° Pdt']
            if (-not $parRef.ContainsKey($k)) { $parRef[$k] = New-Object System.Collections.ArrayList }
            [void]$parRef[$k].Add($r)
        }
    }
    foreach ($r in $res) {
        $e = $r.e; $l = $r.l; $rem = New-Object System.Collections.ArrayList
        if ($l.remarque) { [void]$rem.Add($l.remarque) }
        if ($null -ne $l.tr -and ([string]$e['T2A']).Trim() -eq '0') {
            if (([string]$e['Nom']).ToUpperInvariant().Contains('ESSAI CLINIQUE')) { [void]$rem.Add("Le Journal officiel publie un tarif de responsabilité pour ce code, alors que la colonne T2A de votre export vaut 0 pour cette référence d'essai clinique.") }
            else { [void]$rem.Add("Le Journal officiel publie un tarif de responsabilité pour ce code, alors que la colonne T2A de votre export vaut 0. Ce tarif existe aussi pour la liste en sus des soins médicaux et de réadaptation, ce qui peut expliquer l'écart.") }
        }
        if ($r.autres.Count) { [void]$rem.Add("Le même code $($l.type_code) 13 correspond aussi à la référence $($r.autres -join ', ') de votre export.") }
        $m = @($parRef[[string]$e['N° Pdt']])
        if ($m.Count -gt 1) {
            $types = @($m | ForEach-Object { $_.l.type_code } | Sort-Object -Unique)
            if ($m.Count -eq 2 -and $types.Count -eq 2) { [void]$rem.Add('Cette référence figure sur deux lignes : une pour son prix hospitalier, une pour son prix de ville.') }
            else { [void]$rem.Add("Cette référence figure sur $($m.Count) lignes, car plusieurs prix ou plusieurs dates d'effet sont publiés pour elle.") }
        }
        $r.rem = $rem -join ' '
    }
    # Prix remplacés par un texte plus récent
    foreach ($l in $Base.Remplacees) {
        if ([string]::CompareOrdinal($l.date_effet, $Depuis) -lt 0) { continue }
        foreach ($e in (& $chercher $l)) { [void]$aVerifier.Add(@{ e = $e; l = $l; pourquoi = "Deux textes publient un prix pour ce code à la même date d'effet. Les feuilles « En clair » et « Détail complet » gardent le plus récent. Cette ligne montre le prix du texte le plus ancien, pour contrôle." }) }
    }
    # Les textes à relire, qui ne concernent aucune référence précise, restent affichés 31 jours.
    $limite = (Get-Date).AddDays(-31).ToString('yyyy-MM-dd', $script:Inv)
    # Avis qui corrigent un avis précédent
    foreach ($a in $Base.Avis) {
        $t = $a.texte
        $vide = [ordered]@{ type_code = ''; code = ''; nom = $t.titre; labo = ''; date_effet = $t.nouvelleDate; date_jo = $t.date; num_texte = $t.seq; nor = $t.nor; id_texte = $t.cid; pfht = $null; ppttc = $null; tu = $null; tr = $null; cession = $null; type = 'Avis modificatif' }
        if ($a.touches.Count) {
            foreach ($l in $a.touches) {
                if ($l.date_effet -and [string]::CompareOrdinal($l.date_effet, $Depuis) -lt 0) { continue }
                foreach ($e in (& $chercher $l)) { [void]$aVerifier.Add(@{ e = $e; l = $l; pourquoi = "Un avis modificatif publié au Journal officiel du $(Format-DateFr $t.date) (NOR $($t.nor)) corrige ce prix, ce libellé ou cette date. Le programme a appliqué la correction : elle est à relire." }) }
            }
        }
        elseif ([string]::CompareOrdinal($t.date, $limite) -lt 0) { continue }
        elseif (-not $a.origineConnue -and ($t.corrections.Count -or $t.nouvelleDate) -and $t.titre -match 'prix') {
            [void]$aVerifier.Add(@{ e = $null; l = $vide; pourquoi = "Cet avis corrige un texte (NOR $($t.cible)) que le programme n'a pas lu. La correction est à appliquer à la main." })
        }
        elseif (-not $t.corrections.Count -and -not $t.nouvelleDate) {
            [void]$aVerifier.Add(@{ e = $null; l = $vide; pourquoi = "Cet avis modifie un avis précédent d'une façon que le programme ne sait pas interpréter. Il est à lire." })
        }
    }
    # Anomalies de lecture
    foreach ($t in $Base.Textes) {
        if ([string]::CompareOrdinal($t.date, $limite) -lt 0) { continue }
        if ([string]::CompareOrdinal($t.date, $Depuis) -lt 0 -and @($t.lignes | Where-Object { -not $_.date_effet -or [string]::CompareOrdinal($_.date_effet, $Depuis) -ge 0 }).Count -eq 0 -and @($t.dates.Keys | Where-Object { [string]::CompareOrdinal($_, $Depuis) -ge 0 }).Count -eq 0) { continue }
        foreach ($x in $t.anomalies) {
            [void]$aVerifier.Add(@{ e = $null; l = [ordered]@{ type_code = ''; code = ''; nom = $t.titre; labo = ''; date_effet = ''; date_jo = $t.date; num_texte = $t.seq; nor = $t.nor; id_texte = $t.cid; pfht = $null; ppttc = $null; tu = $null; tr = $null; cession = $null; type = 'Texte à relire' }; pourquoi = $x })
        }
    }
    # Références proches : même nom et même dosage, mais code différent
    $index = @{}
    foreach ($e in $Export) {
        if ($parRef.ContainsKey([string]$e['N° Pdt'])) { continue }
        $n = Get-SansAccent ([string]$e['Nom'])
        if ($n.StartsWith('PREP') -or $n.Contains('ESSAI CLINIQUE')) { continue }
        $d = Get-Dosage $n
        if (-not $d) { continue }
        foreach ($mot in ([regex]::Matches($n, '[A-Z]{4,}') | ForEach-Object { $_.Value } | Sort-Object -Unique)) {
            $k = "$mot|$d"
            if (-not $index.ContainsKey($k)) { $index[$k] = New-Object System.Collections.ArrayList }
            [void]$index[$k].Add($e)
        }
    }
    $proches = @{}
    foreach ($l in $restantes) {
        $n = Get-SansAccent $l.nom
        $mot = [regex]::Match($n, '^[A-Z]{4,}').Value
        $d = Get-Dosage $n
        if (-not $mot -or -not $d -or -not $index.ContainsKey("$mot|$d")) { continue }
        $marque = $n -match '\(' -and $l.type_code -eq 'CIP' -and ([regex]::Match($n, '\(([^()]*)\)').Groups[1].Value -match '[A-Z]{4,}') -and ([regex]::Match($n, '\(([^()]*)\)').Groups[1].Value -notlike "*$mot*")
        $lab = [regex]::Match((Get-SansAccent $l.labo), '[A-Z]{3,}').Value
        foreach ($e in $index["$mot|$d"]) {
            $memeLabo = $lab -and (Get-SansAccent ([string]$e['Fournisseur'])).Contains($lab)
            if (-not ($memeLabo -or $marque -or $l.type_code -eq '')) { continue }
            $k = [string]$e['N° Pdt']; $score = 0
            if ($memeLabo -and -not ([string]$e["$($l.type_code) 13"]).Trim()) { $score = 3 } elseif ($memeLabo) { $score = 2 } elseif ($l.type_code -eq '') { $score = 1 }
            if ($proches.ContainsKey($k) -and $proches[$k].score -ge $score) { continue }
            if ($l.type_code -eq '') { $txt = "Le Journal officiel fixe un tarif unifié pour un groupe générique dont le nom et le dosage correspondent à cette référence. Le texte ne donne pas de code : l'appartenance de votre référence à ce groupe est à confirmer." }
            elseif ($memeLabo -and -not ([string]$e["$($l.type_code) 13"]).Trim()) { $txt = "Le nom, le dosage et le laboratoire correspondent à la ligne du Journal officiel, mais votre export ne donne pas de code $($l.type_code) 13 pour cette référence. Ce prix concerne donc probablement votre produit : c'est à confirmer." }
            elseif ($memeLabo) { $txt = "Le nom, le dosage et le laboratoire correspondent à la ligne du Journal officiel, mais le code est différent : il s'agit sans doute d'une autre présentation, par exemple un conditionnement hospitalier." }
            else { $txt = "La marque et le dosage correspondent à la ligne du Journal officiel, mais ni le code ni le fournisseur ne sont les mêmes : il s'agit sans doute d'un autre produit." }
            $proches[$k] = @{ e = $e; l = $l; pourquoi = $txt; score = $score }
        }
    }
    foreach ($x in ($proches.Values | Sort-Object { - $_.score }, { [string]$_.e['Nom'] })) { [void]$aVerifier.Add($x) }

    $radiations = New-Object System.Collections.ArrayList
    foreach ($l in $Base.Radiations) {
        if ($l.date_effet -and [string]::CompareOrdinal($l.date_effet, $Depuis) -lt 0) { continue }
        if ($ucd.ContainsKey($l.code)) { foreach ($e in $ucd[$l.code]) { [void]$radiations.Add(@{ e = $e; l = $l }) } }
    }
    return @{ Lignes = $res; AVerifier = $aVerifier; Radiations = $radiations; SansCode = $sansCode; Refs = $parRef.Count }
}

function Get-CleLigne($l) {
    $c = $l.code; if (-not $c) { $c = $l.nom }
    return "$($l.nor)|$c|$($l.date_effet)"
}

function Get-Lien([string]$Cid) { return 'https://www.legifrance.gouv.fr/jorf/id/JORFTEXT' + $Cid.PadLeft(12, '0') }

function Get-ValeursModele($e) {
    $v = @(); foreach ($k in $script:Modele) { if ($e) { $v += , $e[$k] } else { $v += , $null } }
    return , $v
}

function Get-TypeAffiche($l) { if ($l.Contains('type')) { return $l.type } else { return (Get-TypePrix $l) } }

# Ordre d'affichage : d'abord les prix plus bas que le prix payé.
$script:RangSens = @{ 'bas' = 0; 'verifier' = 1; 'haut' = 2; 'egal' = 3; 'inconnu' = 4 }
$script:OrdreType = @{ 'Rétrocession et liste en sus' = 0; 'Liste en sus' = 1; 'Rétrocession' = 2; 'Tarif unifié (décision du CEPS)' = 3; 'Prix de ville' = 4 }
$script:EntetesPrix = @('Type de prix', 'PFHT (€)', 'PPTTC (€)', 'Prix de vente HT par UCD aux établissements de santé (€)', 'Tarif de responsabilité HT par UCD (€)', 'Prix limite de vente HT par UCD aux établissements de santé (€)', 'Tarif unifié (€)', "Date d'effet")
$script:EntetesPuht = @('PUHT de l''hôpital (€)', 'Nouveau prix CEPS pour une unité (€)', 'Écart entre le prix CEPS et le PUHT (%)')
$script:EntetesTexte = @('Date du Journal officiel', 'JORF n°', 'Texte n°', 'NOR', 'Intitulé du texte', 'Lien Légifrance', 'Remarque', 'TFR (€)', 'Ajouté le')

function Get-NumTexte($l) { if ($l.num_texte) { return [int]$l.num_texte } else { return $null } }

function New-FeuillePrix($Rap, $Vues, [string]$Jour, [bool]$Premiere, [string]$Nom) {
    $lignes = New-Object System.Collections.ArrayList
    $tri = $Rap.Lignes | Sort-Object { $_.l.date_effet }, { ([string]$_.e['Nom']).ToUpperInvariant() }, { [string]$_.e['N° Pdt'] }, { $script:OrdreType[(Get-TypePrix $_.l)] }
    foreach ($r in $tri) {
        $e = $r.e; $l = $r.l; $aj = $Vues[(Get-CleLigne $l)]
        $vals = (Get-ValeursModele $e) + @((Get-TypePrix $l), $l.pfht, $l.ppttc, $l.cession, $l.tr, $l.plv, $l.tu, (ConvertTo-DateCellule $l.date_effet), $r.puht, $r.unite, @{ formule = 'IF(OR(S{n}="",S{n}=0,T{n}=""),"",T{n}/S{n}-1)'; valeur = $r.ecart }, "$($l.type_code) 13", $l.nom, $l.labo, (ConvertTo-DateCellule $l.date_jo), $l.num_jorf, (Get-NumTexte $l), $l.nor, $l.titre, 'Ouvrir le texte', $r.rem, $l.tfr, (ConvertTo-DateCellule $aj))
        $styles = @(10, 5, 10, 3, 5, 3, 5, 5, 5, 10, 3, 6, 6, 7, 7, 7, 7, 8, 22, 22, 23, 4, 3, 3, 8, 5, 10, 5, 4, 9, 3, 6, 8)
        $h = Get-Hauteur @(@($e['Nom'], 62), @($l.nom, 62), @($r.rem, 78), @($e['Fournisseur'], 30), @($l.labo, 30))
        [void]$lignes.Add(@{ Vals = $vals; Styles = $styles; Lien = (Get-Lien $l.id_texte); Vert = ((-not $Premiere) -and $aj -eq $Jour); Hauteur = $h })
    }
    return @{ Nom = $Nom; NbModele = 10; Fige = 4; Lignes = $lignes; Alerte = 'U'
        Entetes = $script:Modele + $script:EntetesPrix + $script:EntetesPuht + @('Code rapproché', 'Libellé au Journal officiel', 'Laboratoire au Journal officiel') + $script:EntetesTexte
        Largeurs = @(10, 11, 9, 58, 15, 30, 12, 16, 16, 6, 24, 12, 12, 18, 18, 18, 12, 12, 13, 15, 15, 11, 58, 30, 13, 9, 8, 15, 48, 16, 70, 10, 12) }
}

# Première feuille du classeur : peu de colonnes et une phrase d'explication par ligne.
function New-FeuilleClaire($Rap, $Vues, [string]$Jour, [bool]$Premiere) {
    $lignes = New-Object System.Collections.ArrayList
    foreach ($r in ($Rap.Lignes | Sort-Object { $script:RangSens[$_.sens] }, { ([string]$_.e['Nom']).ToUpperInvariant() }, { $_.l.date_effet })) {
        $e = $r.e; $l = $r.l; $aj = $Vues[(Get-CleLigne $l)]
        $vals = @($e['Nom'], $e['Référence'], $e['Fournisseur'], (ConvertTo-DateCellule $l.date_effet), $r.puht, $r.unite, $r.ecart, $r.phrase, (ConvertTo-DateCellule $aj), 'Lire le texte officiel')
        [void]$lignes.Add(@{ Vals = $vals; Styles = @(3, 5, 3, 8, 22, 22, 23, 3, 8, 9); Lien = (Get-Lien $l.id_texte); Vert = ((-not $Premiere) -and $aj -eq $Jour); Hauteur = [Math]::Max(20, (Get-Hauteur @(@($e['Nom'], 42), @($e['Fournisseur'], 21), @($r.phrase, 50)))) })
    }
    return @{ Nom = 'En clair'; NbModele = 10; Fige = 1; Lignes = $lignes; Alerte = 'G'
        Entetes = @('Médicament', 'Référence', 'Fournisseur', 'Nouveau prix à partir du', "Prix payé aujourd'hui, pour une unité (PUHT, en €)", 'Nouveau prix officiel, pour une unité (en €)', 'Différence', 'Ce que cela veut dire', 'Vu pour la première fois le', 'Texte officiel')
        Largeurs = @(44, 12, 26, 14, 19, 19, 13, 52, 15, 21) }
}

function New-FeuilleComplete($Lignes, $Vues, [string]$Jour, [bool]$Premiere) {
    $res = New-Object System.Collections.ArrayList
    foreach ($l in ($Lignes | Sort-Object { if ($_.date_effet) { $_.date_effet } else { '9999' } }, { $script:OrdreType[(Get-TypePrix $_)] }, { $_.nom.ToUpperInvariant() }, { $_.code })) {
        $aj = $Vues[(Get-CleLigne $l)]; $u = $null; $c = $null; $rem = $l.remarque
        if (-not $l.date_effet) { $rem = ("Le Journal officiel ne donne pas de date d'effet pour ce prix. " + $rem).Trim() }
        if ($l.type_code -eq 'UCD') { $u = $l.code } elseif ($l.type_code -eq 'CIP') { $c = $l.code }
        $vals = @($l.nom, $l.labo, $u, $c, (Get-TypePrix $l), $l.pfht, $l.ppttc, $l.cession, $l.tr, $l.plv, $l.tu, (ConvertTo-DateCellule $l.date_effet), (ConvertTo-DateCellule $l.date_jo), $l.num_jorf, (Get-NumTexte $l), $l.nor, $l.titre, 'Ouvrir le texte', $rem, $l.tfr, (ConvertTo-DateCellule $aj), (Get-PrixUnite $l).Prix, (Get-Lien $l.id_texte))
        $styles = @(3, 3, 5, 5, 3, 6, 6, 7, 7, 7, 7, 8, 8, 5, 10, 5, 4, 9, 3, 6, 8, 22, 4)
        [void]$res.Add(@{ Vals = $vals; Styles = $styles; Lien = (Get-Lien $l.id_texte); Vert = ((-not $Premiere) -and $aj -eq $Jour); Hauteur = (Get-Hauteur @(@($l.nom, 68), @($l.labo, 30), @($rem, 78))) })
    }
    return @{ Nom = 'Tous les prix publiés'; NbModele = 4; Fige = 1; Lignes = $res
        Entetes = @('Nom', 'Laboratoire', 'UCD 13', 'CIP 13') + $script:EntetesPrix + $script:EntetesTexte + @('Prix pour une unité (€)', 'Adresse du texte')
        Largeurs = @(62, 30, 16, 16, 24, 12, 12, 18, 18, 18, 12, 12, 13, 9, 8, 15, 48, 16, 70, 10, 12, 14, 30) }
}

function New-FeuilleVerifier($AVerifier) {
    $res = New-Object System.Collections.ArrayList
    foreach ($x in $AVerifier) {
        $l = $x.l; $nom = $null; if ($x.e) { $nom = $x.e['Nom'] }
        $vals = (Get-ValeursModele $x.e) + @((Get-TypeAffiche $l), $l.code, $l.nom, $l.labo, $l.pfht, $l.ppttc, $l.tu, (ConvertTo-DateCellule $l.date_effet), (ConvertTo-DateCellule $l.date_jo), (Get-NumTexte $l), $l.nor, 'Ouvrir le texte', $x.pourquoi)
        [void]$res.Add(@{ Vals = $vals; Styles = @(10, 5, 10, 3, 5, 3, 5, 5, 5, 10, 3, 5, 3, 3, 6, 6, 7, 8, 8, 10, 5, 9, 3); Lien = (Get-Lien $l.id_texte); Vert = $false; Hauteur = (Get-Hauteur @(@($nom, 54), @($l.nom, 50), @($x.pourquoi, 98))) })
    }
    return @{ Nom = 'À vérifier'; NbModele = 10; Fige = 4; Lignes = $res
        Entetes = $script:Modele + @('Type de prix au Journal officiel', 'Code au Journal officiel', 'Libellé au Journal officiel', 'Laboratoire au Journal officiel', 'PFHT (€)', 'PPTTC (€)', 'Tarif unifié (€)', "Date d'effet", 'Date du Journal officiel', 'Texte n°', 'NOR', 'Lien Légifrance', 'Pourquoi vérifier')
        Largeurs = @(10, 11, 9, 50, 15, 26, 12, 16, 16, 6, 22, 16, 46, 26, 11, 11, 11, 12, 13, 8, 15, 16, 90) }
}

function New-FeuilleRadiations($Radiations) {
    $res = New-Object System.Collections.ArrayList
    foreach ($r in ($Radiations | Sort-Object { ([string]$_.e['Nom']).ToUpperInvariant() })) {
        $l = $r.l
        $vals = (Get-ValeursModele $r.e) + @($l.dci, $l.nom, $l.labo, (ConvertTo-DateCellule $l.date_effet), (ConvertTo-DateCellule $l.date_jo), (Get-NumTexte $l), $l.nor, 'Ouvrir le texte')
        [void]$res.Add(@{ Vals = $vals; Styles = @(10, 5, 10, 3, 5, 3, 5, 5, 5, 10, 3, 3, 3, 8, 8, 10, 5, 9); Lien = (Get-Lien $l.id_texte); Vert = $false; Hauteur = (Get-Hauteur @(@($r.e['Nom'], 60), @($l.nom, 60))) })
    }
    return @{ Nom = 'Radiations liste en sus'; NbModele = 10; Fige = 4; Lignes = $res
        Entetes = $script:Modele + @('Dénomination commune internationale', 'Libellé au Journal officiel', 'Laboratoire au Journal officiel', "Date d'effet de la radiation", 'Date du Journal officiel', 'Texte n°', 'NOR', 'Lien Légifrance')
        Largeurs = @(10, 11, 9, 56, 15, 28, 12, 16, 16, 6, 26, 56, 28, 13, 13, 8, 15, 16) }
}

function New-FeuilleTextes($Textes, $Gardees, [string]$Depuis) {
    $res = New-Object System.Collections.ArrayList
    foreach ($t in ($Textes | Sort-Object { $_.date } -Descending)) {
        $actives = @($t.lignes | Where-Object { $_.date_effet -and [string]::CompareOrdinal($_.date_effet, $Depuis) -ge 0 })
        $dates = @($t.lignes | ForEach-Object { $_.date_effet } | Where-Object { $_ } | Sort-Object -Unique | ForEach-Object { Format-DateFr $_ })
        $genre = switch ($t.genre) { 'modificatif' { 'Avis qui corrige un avis précédent.' } 'radiation' { 'Radiation de la liste en sus : voir la feuille correspondante.' } 'tfr' { 'Tarifs forfaitaires de responsabilité par groupe générique : le texte ne donne aucun code.' } default { if ($dates.Count) { "Dates d'effet : " + ($dates -join ', ') + '.' } else { "Aucune date d'effet trouvée." } } }
        $n = 0; if ($Gardees.ContainsKey($t.nor)) { $n = $Gardees[$t.nor] }
        $num = $null; if ($t.seq) { $num = [int]$t.seq }
        [void]$res.Add(@{ Vals = @((ConvertTo-DateCellule $t.date), $t.jorf, $num, $t.nor, $t.titre, $actives.Count, $n, 'Ouvrir le texte', $genre); Styles = @(8, 5, 10, 5, 3, 10, 10, 9, 3); Lien = (Get-Lien $t.cid); Vert = $false; Hauteur = (Get-Hauteur @(@($t.titre, 88), @($genre, 78))) })
    }
    return @{ Nom = 'Textes lus'; NbModele = 9; Fige = 0; Lignes = $res
        Entetes = @('Date du Journal officiel', 'JORF n°', 'Texte n°', 'NOR', 'Intitulé du texte', 'Lignes de prix à partir de la date choisie', 'Lignes du tableau principal issues de ce texte', 'Lien Légifrance', 'Remarque')
        Largeurs = @(14, 9, 8, 15, 80, 16, 16, 16, 70) }
}

function New-FeuilleLisezMoi($Paragraphes) {
    $res = New-Object System.Collections.ArrayList; $i = 0
    foreach ($p in $Paragraphes) {
        $st = 21; $h = [Math]::Max(15, 13 * [Math]::Ceiling($p[1].Length / 125) + 4)
        if ($i -eq 0) { $st = 19; $h = 24 }
        [void]$res.Add(@{ Vals = @($p[0], $p[1]); Styles = @(20, $st); Lien = ''; Vert = $false; Hauteur = $h }); $i++
    }
    return @{ Nom = 'Aide'; NbModele = 0; Fige = 0; Lignes = $res; Entetes = @(); Largeurs = @(34, 120) }
}

function Get-Paragraphes($P, $Rap, $Base, $Infos, $Exp, [int]$NbTotal, $Puht, $Comp) {
    if ($Puht.Actif) { $etatPuht = "Les PUHT viennent du fichier « $($Puht.Fichier) » et sont reliés par la colonne « $($Puht.Lien) ». $($Comp.Comparees) lignes sont comparées : le prix du Journal officiel est inférieur au PUHT sur $($Comp.Inferieures) d'entre elles. Les autres lignes n'ont pas d'écart : $($Comp.SansPuht) n'ont pas de PUHT, $($Comp.Plusieurs) ont plusieurs PUHT différents, et $($Comp.SansUnite) ont un nombre d'unités par boîte illisible (une même ligne peut cumuler deux raisons). La colonne « Remarque » de la feuille « Détail complet » donne la raison." }
    else { $etatPuht = "Aucun PUHT n'a été lu lors de ce passage. Vous pouvez saisir un PUHT à la main dans la feuille « Détail complet » : l'écart se calcule tout seul." }
    $dep = Format-DateFr $P['prix_applicables_depuis']
    $hop = @($Rap.Lignes | Where-Object { $_.l.type_code -eq 'UCD' }).Count
    return @(
        @('Titre', 'Prix de médicaments publiés au Journal officiel, pour les références de l''hôpital'),
        @('Ce que contient ce classeur', "La feuille « En clair » donne l'essentiel : le médicament, le prix payé, le nouveau prix et une phrase qui explique la différence. La feuille « Détail complet » reprend les mêmes lignes avec toutes les informations. Elles contiennent $($Rap.Lignes.Count) lignes, qui concernent $($Rap.Refs) références de l'export « $($Exp.Fichier) ». Chaque ligne associe une référence de l'hôpital à un prix publié au Journal officiel dont la date d'effet est le $dep ou une date ultérieure. $hop lignes portent un prix hospitalier et $($Rap.Lignes.Count - $hop) lignes un prix de ville. Au total, le Journal officiel publie $NbTotal lignes de prix sur cette période."),
        @('Lignes sur fond vert', "Les lignes sur fond vert sont apparues le jour où ce classeur a été produit. Lors du tout premier passage du programme, aucune ligne n'est mise en vert, car toutes sont nouvelles. La colonne « Ajouté le », tout à droite, donne la date à laquelle le programme a vu chaque ligne pour la première fois."),
        @('Règle de rapprochement', "Une ligne du Journal officiel est gardée quand son code à 13 chiffres est strictement identique à un code de l'export : le code UCD 13 (unité commune de dispensation, le code hospitalier du médicament) pour un prix hospitalier, le code CIP 13 (code identifiant de présentation, le code de la boîte) pour un prix de ville. Aucun rapprochement n'est fait sur le nom seul."),
        @('Les dix colonnes du modèle', "Les dix premières colonnes, de « N° Pdt » à « T2A », sont recopiées telles quelles depuis l'export."),
        @('Colonnes ajoutées', "Les colonnes suivantes viennent du Journal officiel. PFHT signifie prix fabricant hors taxes. PPTTC signifie prix public toutes taxes comprises. TFR signifie tarif forfaitaire de responsabilité, la base de remboursement de certains génériques. Le NOR est l'identifiant officiel unique de chaque texte publié."),
        @('Comparaison avec le PUHT', "Le PUHT est le prix unitaire hors taxes payé par l'hôpital. Dans la feuille « Détail complet », trois colonnes placées après la date d'effet donnent le PUHT, le nouveau prix fixé par le CEPS (comité économique des produits de santé) pour une unité, et l'écart entre les deux. Un écart de +10 % signifie que le nouveau prix du CEPS est 10 % plus haut que le PUHT. Un écart négatif, sur fond orange, signifie que le nouveau prix du CEPS est plus bas que ce que paie l'hôpital. $etatPuht"),
        @('Prix utilisé pour comparer', "Pour un code UCD, le Journal officiel donne déjà le prix d'une unité. Le programme prend le prix limite de vente aux établissements de santé, sinon le prix de cession, sinon le tarif. Pour un code CIP, il divise le prix fabricant hors taxes (PFHT) par le nombre d'unités de la boîte. Le PFHT est un prix de ville : l'hôpital peut avoir négocié un prix beaucoup plus bas."),
        @('Types de prix', "« Prix de ville » désigne le prix de la boîte vendue en officine. « Rétrocession » désigne le prix de cession, c'est-à-dire le prix auquel le laboratoire vend aux hôpitaux un médicament que leur pharmacie délivre à des patients non hospitalisés. « Liste en sus » désigne le tarif de responsabilité et le prix limite de vente d'un médicament que l'hôpital facture en plus du séjour. Le tarif unifié est un tarif commun à toutes les spécialités d'un même groupe générique."),
        @('Feuille « À vérifier »', "Cette feuille contient $($Rap.AVerifier.Count) lignes que le programme ne peut pas trancher seul : avis qui corrige un avis précédent, date d'effet absente, prix publié deux fois pour la même date, ou référence dont le nom correspond mais pas le code. La dernière colonne explique chaque cas. Les textes à relire en entier restent affichés 31 jours."),
        @('Limite liée aux codes', "L'export compte $($Exp.Lignes.Count) références, dont $($Rap.SansCode) n'ont ni code UCD ni code CIP à 13 chiffres. Elles ne peuvent pas être rapprochées."),
        @('Ancien prix', "Le Journal officiel publie le nouveau prix sans l'ancien : ce classeur ne dit donc pas si un prix baisse ou monte."),
        @('Source', "Les prix viennent des archives publiques du Journal officiel, déposées par la DILA, l'administration qui publie Légifrance. Le dernier Journal officiel lu est celui du $(Format-DateFr $Infos.Dernier). Le programme VeillePrixJO $script:Version a produit ce classeur le $((Get-Date).ToString('dd/MM/yyyy à HH:mm', $script:Inv))."))
}

# Écrit la liste publique des prix pour la page web. Ce fichier ne contient aucune donnée d'hôpital.
function Save-Publication([string]$Chemin, $Base, $Vues, $Infos, $P) {
    New-Dossier $Chemin
    $depuis = $P['prix_applicables_depuis']
    $limite = (Get-Date).AddDays(-31).ToString('yyyy-MM-dd', $script:Inv)
    $corrige = @{}
    foreach ($a in $Base.Avis) { foreach ($l in $a.touches) { $corrige[(Get-CleLigne $l)] = "$(Format-DateFr $a.texte.date) (NOR $($a.texte.nor))" } }
    $ligne = {
        param($l)
        $u = Get-PrixUnite $l
        $o = [ordered]@{ id = $l.id_texte; nor = $l.nor; jo = $l.date_jo; jorf = $l.num_jorf; type = $l.type_code; code = $l.code; nom = $l.nom; labo = $l.labo; date = $l.date_effet; genre = (Get-TypePrix $l) }
        foreach ($ch in $script:ChampsPrix) { if ($null -ne $l[$ch]) { $o[$ch] = $l[$ch] } }
        if ($null -ne $u.Prix) { $o.unite = $u.Prix; if ($u.Unites -gt 1) { $o.boite = $u.Unites } }
        if ($l.remarque) { $o.remarque = $l.remarque }
        $k = Get-CleLigne $l
        if ($Vues.ContainsKey($k)) { $o.vu = $Vues[$k] }
        if ($corrige.ContainsKey($k)) { $o.corrige = $corrige[$k] }
        return $o
    }
    $textes = New-Object System.Collections.ArrayList
    foreach ($a in $Base.Avis) {
        $t = $a.texte
        if ($a.touches.Count -or [string]::CompareOrdinal($t.date, $limite) -lt 0) { continue }
        if (-not $a.origineConnue -and ($t.corrections.Count -or $t.nouvelleDate) -and $t.titre -match 'prix') { $x = "Cet avis corrige un texte (NOR $($t.cible)) que le programme n'a pas lu. La correction est à appliquer à la main." }
        elseif (-not $t.corrections.Count -and -not $t.nouvelleDate) { $x = "Cet avis modifie un avis précédent d'une façon que le programme ne sait pas interpréter. Il est à lire." }
        else { continue }
        [void]$textes.Add([ordered]@{ id = $t.cid; nor = $t.nor; jo = $t.date; titre = $t.titre; pourquoi = $x })
    }
    foreach ($t in $Base.Textes) {
        if ([string]::CompareOrdinal($t.date, $limite) -lt 0) { continue }
        if ([string]::CompareOrdinal($t.date, $depuis) -lt 0 -and @($t.lignes | Where-Object { -not $_.date_effet -or [string]::CompareOrdinal($_.date_effet, $depuis) -ge 0 }).Count -eq 0 -and @($t.dates.Keys | Where-Object { [string]::CompareOrdinal($_, $depuis) -ge 0 }).Count -eq 0) { continue }
        foreach ($x in $t.anomalies) { [void]$textes.Add([ordered]@{ id = $t.cid; nor = $t.nor; jo = $t.date; titre = $t.titre; pourquoi = $x }) }
    }
    foreach ($s in $Infos.Suspects) {
        if ([string]::CompareOrdinal($s.date_jo, $limite) -lt 0) { continue }
        [void]$textes.Add([ordered]@{ id = $s.id_texte; nor = $s.nor; jo = $s.date_jo; titre = $s.titre; pourquoi = "Ce texte semble contenir des prix de médicaments, mais son titre ne correspond à aucun modèle connu du programme. Il est à lire." })
    }
    $installe = ''; if ($Vues.Count) { $installe = @($Vues.Values | Sort-Object)[0] }
    $tout = [ordered]@{
        version = $script:Version; genere_le = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ', $script:Inv); dernier_jo = $Infos.Dernier; installe_le = $installe; prix_depuis = $depuis
        alertes = @($script:Alertes); lignes = @($Base.Lignes | ForEach-Object { & $ligne $_ }); remplacees = @($Base.Remplacees | ForEach-Object { & $ligne $_ })
        radiations = @($Base.Radiations | ForEach-Object { [ordered]@{ id = $_.id_texte; nor = $_.nor; jo = $_.date_jo; code = $_.code; nom = $_.nom; dci = $_.dci; labo = $_.labo; date = $_.date_effet } })
        textes = @($textes)
    }
    $f = Join-Path $Chemin 'prix.json'
    [IO.File]::WriteAllText($f + '.tmp', ($tout | ConvertTo-Json -Depth 6 -Compress), (New-Object Text.UTF8Encoding($false)))
    if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force }
    Move-Item -LiteralPath ($f + '.tmp') -Destination $f
    Write-Journal "Page web : $(@($tout.lignes).Count) lignes de prix écrites dans prix.json."
}

function Format-Prix($v) { if ($null -eq $v) { return '' } else { return ([decimal]$v).ToString('#,0.00##', $script:Fr) + ' €' } }

# Écrit les fichiers que lit la fenêtre du programme. Ils restent sur l'ordinateur.
function Save-Affichage([string]$Affichage, $Rap, $Vues, $Infos, $P, [string]$NomExport, $Puht, [string]$Classeur, [string]$Complet, [int]$NbTotal) {
    $lignes = @(); $verif = @()
    if ($Rap) {
        $lignes = @($Rap.Lignes | Sort-Object { $script:RangSens[$_.sens] }, { ([string]$_.e['Nom']).ToUpperInvariant() }, { $_.l.date_effet } | ForEach-Object {
                $l = $_.l; $detail = ''
                if ($l.type_code -eq 'CIP' -and $_.boite -gt 1) { $detail = "boîte de $($_.boite) : $(Format-Prix $l.pfht)" }
                elseif ($l.type_code -eq 'CIP' -and $null -eq $_.unite) { $detail = "la boîte : $(Format-Prix $l.pfht)" }
                [pscustomobject]@{ nom = $_.e['Nom']; reference = $_.e['Référence']; fournisseur = $_.e['Fournisseur']; type = (Get-TypePrix $l); date_effet = $l.date_effet; puht = (Format-Prix $_.puht); prix = (Format-Prix $_.unite); detail = $detail; sens = $_.sens; phrase = $_.phrase; ajoute_le = $Vues[(Get-CleLigne $l)]; lien = (Get-Lien $l.id_texte); remarque = $_.rem }
            })
        $verif = @($Rap.AVerifier | ForEach-Object {
                $n = ''; $ref = ''; if ($_.e) { $n = $_.e['Nom']; $ref = $_.e['Référence'] }
                [pscustomobject]@{ nom = $n; reference = $ref; libelle = $_.l.nom; date_jo = $_.l.date_jo; pourquoi = $_.pourquoi; lien = (Get-Lien $_.l.id_texte) }
            })
    }
    foreach ($x in @(@('lignes.csv', $lignes), @('a_verifier.csv', $verif))) {
        $f = Join-Path $Affichage $x[0]
        if (@($x[1]).Count) { Save-Csv $x[1] $f } elseif (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force }
    }
    $installe = ''; if ($Vues.Count) { $installe = @($Vues.Values | Sort-Object)[0] }
    $res = [ordered]@{ date = (Get-Date).ToString('yyyy-MM-dd HH:mm', $script:Inv); dernier_jo = $Infos.Dernier; installe_le = $installe; prix_depuis = $P['prix_applicables_depuis']; export = $NomExport; puht = $(if ($Puht -and $Puht.Actif) { $Puht.Fichier } else { '' }); classeur = $Classeur; liste_complete = $Complet; total_publie = $NbTotal }
    Save-Csv @($res.Keys | ForEach-Object { [pscustomobject]@{ cle = $_; valeur = $res[$_] } }) (Join-Path $Affichage 'resume.csv')
}

function Invoke-Releve($P, [string]$Donnees, [string]$Resultats, [string]$Export, [string]$ArchiveMaxi = '', [bool]$MatinSeulement = $false, [string]$BaseInitiale = '', [string]$Affichage = '') {
    New-Dossier $Donnees; New-Dossier $Resultats
    $jour = (Get-Date).ToString('yyyy-MM-dd', $script:Inv)
    $infos = Update-Textes $P $Donnees $ArchiveMaxi $MatinSeulement
    Set-Avancement 76 'Relevé des prix de médicaments'
    $base = Get-BasePrix $Donnees $infos.Sequences $BaseInitiale
    $depuis = $P['prix_applicables_depuis']
    $toutes = @($base.Lignes | Where-Object { $_.date_effet -and [string]::CompareOrdinal($_.date_effet, $depuis) -ge 0 })
    $sansDate = @($base.Lignes | Where-Object { -not $_.date_effet })
    Write-Journal "$($base.Textes.Count) textes compris, $($toutes.Count) lignes de prix applicables à partir du $(Format-DateFr $depuis), et $($sansDate.Count) lignes sans date d'effet."

    $ficVues = Join-Path $Donnees 'premieres_vues.csv'; $vues = @{}; $premiere = -not (Test-Path -LiteralPath $ficVues)
    if (-not $premiere) { foreach ($x in (Import-Csv -LiteralPath $ficVues -Delimiter ';' -Encoding UTF8)) { $vues[$x.cle] = $x.date } }
    # Le jour de l'installation, tout est nouveau : aucune ligne n'est mise en vert, même si le relevé est relancé.
    if (-not $premiere -and $vues.Count -and @($vues.Values | Sort-Object)[0] -eq $jour) { $premiere = $true }
    $neuves = 0
    foreach ($l in $base.Lignes) { $k = Get-CleLigne $l; if (-not $vues.ContainsKey($k)) { $vues[$k] = $jour; $neuves++ } }

    $complet = Save-Classeur (Join-Path $Resultats 'Prix_JO_liste_complete.xlsx') @((New-FeuilleComplete ($toutes + $sansDate) $vues $jour $premiere))
    $rap = $null; $fichier = ''; $puht = $null; $nomExport = ''
    if ($Export) {
        Set-Avancement 86 'Comparaison avec vos produits'
        $exp = Read-Tableau $Export "L'export des produits" $script:Modele
        Write-Journal "Export lu : $($exp.Fichier), $($exp.Lignes.Count) références."
        $age = [int]((Get-Date) - $exp.Date).TotalDays
        if ($age -gt [int]$P['age_maxi_export_jours']) { Add-Alerte "L'export des produits date de $age jours. Il faut peut-être en déposer un plus récent." }
        $rap = Join-Export $base $exp.Lignes $depuis
        $puht = @{ Actif = $false; Prix = @{}; Lien = 'N° Pdt'; Fichier = '' }
        try { $puht = Read-Puht $P $exp $Dossier }
        catch { Add-Alerte "La comparaison avec le PUHT n'a pas pu être faite. $($_.Exception.Message)" }
        $comp = Add-Comparaison $rap $puht
        if ($puht.Actif) { Write-Journal "PUHT lus dans $($puht.Fichier) : $($comp.Comparees) lignes comparées, dont $($comp.Inferieures) où le prix du Journal officiel est inférieur au PUHT." }
        foreach ($s in $infos.Suspects) {
            if ([string]::CompareOrdinal($s.date_jo, (Get-Date).AddDays(-31).ToString('yyyy-MM-dd', $script:Inv)) -lt 0) { continue }
            [void]$rap.AVerifier.Add(@{ e = $null; l = [ordered]@{ type_code = ''; code = ''; nom = $s.titre; labo = ''; date_effet = ''; date_jo = $s.date_jo; num_texte = ''; nor = $s.nor; id_texte = $s.id_texte; pfht = $null; ppttc = $null; tu = $null; tr = $null; cession = $null; type = 'Texte non reconnu' }; pourquoi = "Ce texte semble contenir des prix de médicaments, mais son titre ne correspond à aucun modèle connu du programme. Il est à lire." })
        }
        Set-Avancement 93 'Préparation du tableau Excel'
        $gardees = @{}; foreach ($r in $rap.Lignes) { $gardees[$r.l.nor] = 1 + [int]$gardees[$r.l.nor] }
        $feuilles = @((New-FeuilleClaire $rap $vues $jour $premiere), (New-FeuilleVerifier $rap.AVerifier), (New-FeuillePrix $rap $vues $jour $premiere 'Détail complet'), (New-FeuilleRadiations $rap.Radiations), (New-FeuilleTextes $base.Textes $gardees $depuis), (New-FeuilleLisezMoi (Get-Paragraphes $P $rap $base $infos $exp $toutes.Count $puht $comp)))
        $fichier = Save-Classeur (Join-Path $Resultats 'Prix_JO_references_hopital.xlsx') $feuilles
        $nouvelles = @($rap.Lignes | Where-Object { $vues[(Get-CleLigne $_.l)] -eq $jour }).Count
        if ($premiere) { $nouvelles = 0 }
        Write-Journal "$($rap.Lignes.Count) lignes pour $($rap.Refs) références de l'hôpital, dont $nouvelles nouvelles aujourd'hui ; $($rap.AVerifier.Count) lignes à vérifier."
    }
    Save-Csv @($vues.Keys | Sort-Object | ForEach-Object { [pscustomobject]@{ cle = $_; date = $vues[$_] } }) $ficVues
    if ($Affichage) {
        if ($Export) { $nomExport = $exp.Fichier }
        Save-Affichage $Affichage $rap $vues $infos $P $nomExport $puht $fichier $complet $toutes.Count
    }
    if ($infos.Dernier -and -not $ArchiveMaxi) {
        $retard = [int]((Get-Date).Date - [datetime]::ParseExact($infos.Dernier, 'yyyy-MM-dd', $script:Inv)).TotalDays
        if ($retard -gt 4) { Add-Alerte "Le dernier Journal officiel lu date de $retard jours. Le site de la DILA est peut-être en retard." }
    }
    return @{ Vues = $vues; Base = $base; Toutes = $toutes; Rapprochement = $rap; Classeur = $fichier; Complet = $complet; Infos = $infos }
}

# ---------------------------------------------------------------------------- comparaison à une référence
function Compare-Prix($Attendues, $Obtenues, [string[]]$Champs) {
    # Attendues et Obtenues : tables indexées par clé. Un champ vide dans la référence n'est pas comparé.
    $r = @{ Identiques = 0; Ecarts = New-Object System.Collections.ArrayList; Absentes = New-Object System.Collections.ArrayList }
    foreach ($k in $Attendues.Keys) {
        if (-not $Obtenues.ContainsKey($k)) { [void]$r.Absentes.Add($k); continue }
        $a = $Attendues[$k]; $o = $Obtenues[$k]; $diff = @()
        foreach ($ch in $Champs) { if ($null -ne $a[$ch] -and $a[$ch] -ne $o[$ch]) { $diff += "$ch attendu $($a[$ch]), obtenu $($o[$ch])" } }
        if ($diff.Count) { [void]$r.Ecarts.Add("$k : $($diff -join ' ; ')") } else { $r.Identiques++ }
    }
    return $r
}

function Read-ReferenceCsv([string]$Fichier) {
    $t = @{}
    foreach ($x in (Import-Csv -LiteralPath $Fichier -Delimiter ';' -Encoding UTF8)) {
        $h = @{ nor = $x.nor; date_jo = $x.date_jo }
        foreach ($ch in $script:ChampsPrix) { if ($x.$ch) { $h[$ch] = [decimal]::Parse($x.$ch, $script:Inv) } else { $h[$ch] = $null } }
        $t["$($x.nor)|$($x.code)|$($x.date_effet)"] = $h
    }
    return $t
}

# Crée la tâche planifiée de Windows : un relevé chaque matin, rattrapé dès que possible si le poste était éteint.
function Install-Tache($P) {
    $heure = '07:40'; if ($P.ContainsKey('heure_du_releve') -and $P['heure_du_releve']) { $heure = $P['heure_du_releve'] }
    if ($heure -notmatch '^([01]\d|2[0-3]):[0-5]\d$') { throw 'Le réglage « heure_du_releve » doit être une heure au format HH:MM' }
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $prog = Join-Path $Dossier 'VeillePrixJO.ps1'
    $action = New-ScheduledTaskAction -Execute $ps -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$prog`"" -WorkingDirectory $Dossier
    $declencheur = New-ScheduledTaskTrigger -Daily -At $heure
    $options = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 2)
    [void](Register-ScheduledTask -TaskName 'VeillePrixJO' -Action $action -Trigger $declencheur -Settings $options -Description 'Relevé quotidien des prix de médicaments publiés au Journal officiel' -Force)
    Write-Journal "La tâche planifiée « VeillePrixJO » est créée. Le relevé se lancera chaque jour à $heure, ou dès que possible si le poste était éteint. La session Windows doit être ouverte."
}

function Invoke-Test($P) {
    $racine = Join-Path $Dossier 'test'
    if (Test-Path -LiteralPath $racine) { Remove-Item -LiteralPath $racine -Recurse -Force }
    New-Dossier $racine; New-Dossier $resultats
    $ref = Join-Path $Dossier 'reference'
    $rapport = New-Object System.Collections.ArrayList
    $dire = { param($s) [void]$rapport.Add($s); Write-Host $s }
    & $dire "Test du programme VeillePrixJO $script:Version, le $((Get-Date).ToString('dd/MM/yyyy à HH:mm', $script:Inv)) (PowerShell $($PSVersionTable.PSVersion))"
    & $dire ''
    $q = @{}; foreach ($k in $P.Keys) { $q[$k] = $P[$k] }
    $q['fichier_puht'] = Join-Path $ref 'PUHT_fictif.xlsx'; $q['colonne_puht'] = ''; $q['colonne_lien_puht'] = ''
    $q['prix_applicables_depuis'] = '2027-01-01'; $q['lire_depuis'] = '2026-08-01'; $q['age_maxi_export_jours'] = '100000'
    $chrono = [Diagnostics.Stopwatch]::StartNew()
    $r = Invoke-Releve $q (Join-Path $racine 'donnees') (Join-Path $racine 'resultats') (Join-Path $ref 'Export_fictif.xlsx') 'JORF_20261217-999999.tar.gz' $true (Join-Path $ref 'base_initiale.csv')
    $chrono.Stop()
    $succes = $true
    & $dire ''
    & $dire '1. Lecture du Journal officiel'
    $attendues = Read-ReferenceCsv (Join-Path $ref 'prix_attendus.csv')
    $obtenues = @{}
    # Seules les lignes lues dans les archives comptent ici, pas celles de la base de départ.
    $enLigne = @($r.Base.Textes | Where-Object { $_.origine -eq 'archive' })
    foreach ($t in $enLigne) { foreach ($l in $t.lignes) { $c = $l.code; if (-not $c) { $c = $l.nom }; $obtenues["$($l.nor)|$c|$($l.date_effet)"] = $l } }
    $debut = '9999-12-31'; if ($r.Infos.Premier) { $debut = $r.Infos.Premier }
    $hors = @($attendues.Keys | Where-Object { $attendues[$_].date_jo -lt $debut })
    foreach ($k in $hors) { $attendues.Remove($k) }
    $c1 = Compare-Prix $attendues $obtenues $script:ChampsPrix
    & $dire "   $($c1.Identiques) lignes de prix identiques à la référence sur $($attendues.Count)."
    foreach ($x in ($c1.Absentes | Select-Object -First 15)) { & $dire "   ABSENTE : $x" }
    foreach ($x in ($c1.Ecarts | Select-Object -First 15)) { & $dire "   ÉCART : $x" }
    if ($hors.Count) { & $dire "   $($hors.Count) lignes de la référence n'ont pas pu être contrôlées, car leurs archives ne sont plus en ligne." }
    if ($c1.Absentes.Count -or $c1.Ecarts.Count -or $c1.Identiques -eq 0) { $succes = $false }
    & $dire ''
    & $dire "2. Rapprochement avec l'export fictif et comparaison avec les PUHT fictifs"
    $c2 = Compare-Classeurs (Join-Path $ref 'Resultat_attendu_export_fictif.xlsx') $r.Classeur
    & $dire "   $($c2.Identiques) lignes identiques au classeur attendu sur $($c2.Attendues)."
    foreach ($x in ($c2.Absentes | Select-Object -First 15)) { & $dire "   ABSENTE : $x" }
    foreach ($x in ($c2.Ecarts | Select-Object -First 15)) { & $dire "   ÉCART : $x" }
    foreach ($x in ($c2.EnPlus | Select-Object -First 15)) { & $dire "   EN TROP : $x" }
    if ($c2.Absentes.Count -or $c2.Ecarts.Count -or $c2.EnPlus.Count -or $c2.Identiques -eq 0) { $succes = $false }
    & $dire ''
    if ($script:Alertes.Count) { & $dire '3. Alertes levées pendant le test'; foreach ($x in $script:Alertes) { & $dire "   $x" }; & $dire '' }
    & $dire ("Durée : {0:0} secondes." -f $chrono.Elapsed.TotalSeconds)
    if ($succes) { & $dire 'RÉSULTAT : TEST RÉUSSI' } else { & $dire 'RÉSULTAT : TEST ÉCHOUÉ' }
    [IO.File]::WriteAllText((Join-Path $resultats 'RAPPORT_DE_TEST.txt'), (($rapport -join "`r`n") + "`r`n"), (New-Object Text.UTF8Encoding($true)))
    return $succes
}

# Compare deux classeurs produits sur le même modèle de colonnes.
function Compare-Classeurs([string]$FicReference, [string]$FicObtenu) {
    $cols = @('PFHT (€)', 'PPTTC (€)', 'Prix de vente HT par UCD aux établissements de santé (€)', 'Tarif de responsabilité HT par UCD (€)', 'Prix limite de vente HT par UCD aux établissements de santé (€)', 'Tarif unifié (€)')
    $lire = {
        param($fic)
        $t = @{}
        foreach ($o in (Read-Xlsx $fic (@('N° Pdt', 'Code rapproché', "Date d'effet") + $cols))) {
            $code = $o[[string]$o['Code rapproché']]
            $d = ([datetime]'1899-12-30').AddDays([double]$o["Date d'effet"]).ToString('dd/MM/yyyy', $script:Inv)
            $h = @{ nor = $o['NOR'] }
            foreach ($c in $cols) { $h[$c] = $o[$c] }
            foreach ($c in $script:Modele) { $h[$c] = [string]$o[$c] }
            foreach ($c in $script:EntetesPuht) {
                if (-not $o.ContainsKey($c)) { $h[$c] = $null } elseif ($null -eq $o[$c]) { $h[$c] = '(vide)' } else { $h[$c] = [string][Math]::Round([decimal]$o[$c], 5) }
            }
            $t["$($o['Référence']) - $($o['Nom']) - code $code - au $d"] = $h
        }
        return $t
    }
    $a = & $lire $FicReference; $b = & $lire $FicObtenu
    $r = Compare-Prix $a $b ($cols + $script:Modele + $script:EntetesPuht)
    $r.Attendues = $a.Count
    $r.EnPlus = @($b.Keys | Where-Object { -not $a.ContainsKey($_) } | Sort-Object | ForEach-Object { "$_ (NOR $($b[$_].nor))" })
    return $r
}

# ---------------------------------------------------------------------------- programme principal
$code = 0
$verrou = $null
$occupe = $false
try {
    New-Dossier (Join-Path $Dossier 'journal')
    $script:FichierJournal = Join-Path (Join-Path $Dossier 'journal') ('{0:yyyy-MM}.txt' -f (Get-Date))
    $P = Read-Parametres (Join-Path $Dossier 'reglages.txt')
    foreach ($k in @('adresse_archives', 'lire_depuis', 'prix_applicables_depuis', 'dossier_resultats', 'export', 'age_maxi_export_jours')) { if (-not $P.ContainsKey($k)) { throw "Le réglage « $k » manque dans reglages.txt" } }
    foreach ($k in @('lire_depuis', 'prix_applicables_depuis')) {
        $m = [regex]::Match($P[$k], '^(\d\d)/(\d\d)/(\d{4})$')
        if (-not $m.Success) { throw "Le réglage « $k » doit être une date au format JJ/MM/AAAA" }
        $P[$k] = "$($m.Groups[3].Value)-$($m.Groups[2].Value)-$($m.Groups[1].Value)"
    }
    $resultats = $P['dossier_resultats']; if (-not [IO.Path]::IsPathRooted($resultats)) { $resultats = Join-Path $Dossier $resultats }
    $resultats = [IO.Path]::GetFullPath($resultats)
    $affichage = Join-Path $Dossier 'affichage'; New-Dossier $affichage
    $export = $P['export']; if ($export -and -not [IO.Path]::IsPathRooted($export)) { $export = Join-Path $Dossier $export }
    try { $verrou = New-Object IO.FileStream((Join-Path $Dossier 'en_cours.verrou'), [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None) }
    catch { $occupe = $true; throw 'Une recherche est déjà en cours sur cet ordinateur. Attendez qu''elle se termine.' }
    $script:FichierAvancement = Join-Path $affichage 'avancement.txt'
    Set-Avancement 1 'Démarrage'

    if ($Mode -eq 'Test') { if (-not (Invoke-Test $P)) { $code = 1 } }
    elseif ($Mode -eq 'Installer') { Install-Tache $P }
    else {
        if ($Mode -eq 'Comparer') {
            if (-not $Reference -or -not (Test-Path -LiteralPath $Reference)) { throw "Le classeur de référence est introuvable : $Reference" }
            $Reference = (Resolve-Path -LiteralPath $Reference).ProviderPath
        }
        if ($Publication) { $export = '' }
        Write-Journal "--- Relevé du $((Get-Date).ToString('dd/MM/yyyy', $script:Inv)) ---"
        $r = Invoke-Releve $P (Join-Path $Dossier 'donnees') $resultats $export '' $false (Join-Path (Join-Path $Dossier 'reference') 'base_initiale.csv') $affichage
        if ($Publication) { Save-Publication $Publication $r.Base $r.Vues $r.Infos $P }
        if ($Mode -eq 'Comparer') {
            if (-not $r.Classeur) { throw "La comparaison a besoin d'un export : remplissez le réglage « export »." }
            $c = Compare-Classeurs $Reference $r.Classeur
            $txt = @("Comparaison avec $([IO.Path]::GetFileName($Reference)), le $((Get-Date).ToString('dd/MM/yyyy à HH:mm', $script:Inv))", '', "$($c.Identiques) lignes identiques sur les $($c.Attendues) lignes de la référence.", '', "Lignes de la référence absentes du nouveau résultat : $($c.Absentes.Count)") + @($c.Absentes | ForEach-Object { "   $_" }) + @('', "Lignes présentes des deux côtés mais différentes : $($c.Ecarts.Count)") + @($c.Ecarts | ForEach-Object { "   $_" }) + @('', "Lignes nouvelles, absentes de la référence : $($c.EnPlus.Count)") + @($c.EnPlus | ForEach-Object { "   $_" })
            [IO.File]::WriteAllText((Join-Path $resultats 'COMPARAISON.txt'), (($txt -join "`r`n") + "`r`n"), (New-Object Text.UTF8Encoding($true)))
            $txt | Select-Object -First 40 | ForEach-Object { Write-Host $_ }
        }
        $etat = 'OK'; if ($script:Alertes.Count) { $etat = 'ATTENTION'; $code = 2 }
        $lignesEtat = @("État du dernier relevé : $etat", "Date du relevé : $((Get-Date).ToString('dd/MM/yyyy à HH:mm', $script:Inv))", "Dernier Journal officiel lu : $(Format-DateFr $r.Infos.Dernier)") + @($script:Alertes | ForEach-Object { "- $_" })
        [IO.File]::WriteAllText((Join-Path $resultats 'ETAT.txt'), (($lignesEtat -join "`r`n") + "`r`n"), (New-Object Text.UTF8Encoding($true)))
    }
}
catch {
    $code = 1
    $msg = $_.Exception.Message
    try { Write-Journal "$msg  [ligne $($_.InvocationInfo.ScriptLineNumber)]" 'ERREUR' } catch { Write-Host "ERREUR : $msg" }
    try {
        if (-not $occupe -and @('Quotidien', 'Comparer') -contains $Mode -and (Get-Variable resultats -ErrorAction SilentlyContinue) -and $resultats) {
            New-Dossier $resultats
            [IO.File]::WriteAllText((Join-Path $resultats 'ETAT.txt'), "État du dernier relevé : ERREUR`r`nDate du relevé : $((Get-Date).ToString('dd/MM/yyyy à HH:mm', $script:Inv))`r`n- $msg`r`nLe classeur n'a pas été mis à jour. Le détail est dans le dossier journal.`r`n", (New-Object Text.UTF8Encoding($true)))
        }
    }
    catch { Write-Host 'Le fichier ETAT.txt n''a pas pu être écrit.' }
}
finally { Set-Avancement 100 'Terminé'; if ($verrou) { $verrou.Dispose(); Remove-Item -LiteralPath (Join-Path $Dossier 'en_cours.verrou') -Force -ErrorAction SilentlyContinue } }
exit $code
