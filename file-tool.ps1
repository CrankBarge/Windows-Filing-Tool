# File tool, version 6
# Drop files in a window, check the suggested name and folder, then file them.
# Version 5 copies the naming style of the files already in the chosen folder.
# Version 6 is faster to type in, and finds folders using rare words and file names.
# Runs only on this PC. It contains no internet command and never overwrites a file.
param(
    [Parameter(Mandatory = $true)][string]$Root,
    [string]$DataDir = (Join-Path $HOME 'file-tool-data'),
    [switch]$NoWindow,
    [switch]$NoFileWords    # do not read file names to help find folders
)
$ErrorActionPreference = 'Stop'
$Root = (Resolve-Path -LiteralPath $Root).ProviderPath
if ($Root.Length -gt 3) { $Root = $Root.TrimEnd('\', '/') }   # keep a drive root such as D:\ as it is
$HistoryFile = Join-Path $DataDir 'history.csv'
$CacheFile = Join-Path $DataDir 'names-cache.tsv'

# ---------- 1. Logic ----------

$SmallWords = 'de', 'du', 'des', 'la', 'le', 'les', 'et', 'en', 'un', 'une', 'the', 'of', 'and', 'for', 'to', 'in', 'my'

# Cut a text into simple lowercase words, without accents, numbers or small words
function Get-Words([string]$Text) {
    $plain = $Text.Normalize([Text.NormalizationForm]::FormD) -replace '\p{Mn}', ''
    @($plain.ToLowerInvariant() -split '[^a-z]+' | Where-Object { $_.Length -ge 2 -and $SmallWords -notcontains $_ } | Select-Object -Unique)
}

function Get-Years([string]$Text) {
    @([regex]::Matches($Text, '(?<!\d)(19|20)\d\d(?!\d)') | ForEach-Object { $_.Value } | Select-Object -Unique)
}

# List every folder under the root, as short paths
function Get-Folders([string]$Path, [int]$Depth = 0) {
    if ($Depth -ge 8) { return }
    try { $children = [IO.Directory]::GetDirectories($Path) } catch { return }
    foreach ($child in ($children | Sort-Object)) {
        if ([IO.Path]::GetFileName($child).StartsWith('.')) { continue }
        $child.Substring($Root.Length + 1)
        Get-Folders $child ($Depth + 1)
    }
}

# French and English words that mean the same. A match through them counts a little less.
$SynonymGroups = @(
    'insurance assurance assurances', 'car voiture auto vehicule', 'tax taxes taxe impot impots fiscal',
    'payslip payslips paie salaire salary fiche', 'invoice invoices facture factures bill', 'contract contracts contrat contrats agreement',
    'bank banque', 'health sante medical medicale mutuelle', 'home house maison domicile', 'rent loyer bail lease',
    'school ecole scolaire education', 'travel voyage trip', 'pension retraite', 'loan pret credit', 'mortgage hypotheque',
    'energy energie electricity electricite gas gaz', 'water eau', 'phone telephone mobile', 'internet wifi',
    'warranty garantie', 'manual notice', 'receipt receipts recu recus ticket', 'statement releve extrait',
    'report rapport', 'project projet', 'meeting reunion', 'legal juridique notary notaire', 'property propriete immobilier',
    'garden jardin', 'holiday holidays vacances conges', 'flight vol avion', 'dentist dentiste dental', 'doctor medecin',
    'passport passeport', 'identity identite', 'certificate certificat attestation', 'diploma diplome'
)
$script:Synonyms = @{}
foreach ($group in $SynonymGroups) {
    $members = @($group -split ' ')
    foreach ($member in $members) { $script:Synonyms[$member] = @($members | Where-Object { $_ -ne $member }) }
}

# Cut a text into words once, then remember the answer
$script:wordMemo = @{}
function Get-WordsCached([string]$Text) {
    if (-not $script:wordMemo.ContainsKey($Text)) { $script:wordMemo[$Text] = [string[]]@(Get-Words $Text) }
    $script:wordMemo[$Text]
}

# Lowercase text without accents, to search inside folder names
function Get-Norm([string]$Text) {
    ($Text.Normalize([Text.NormalizationForm]::FormD) -replace '\p{Mn}', '').ToLowerInvariant()
}

function Add-Posting($Table, [string]$Word, [int]$Index) {
    if (-not $Table.ContainsKey($Word)) { $Table[$Word] = New-Object Collections.ArrayList }
    [void]$Table[$Word].Add($Index)
}

# Words found in the file names of a folder (names only). Remembered on disk until the folder changes.
function Read-NameCache {
    $cache = @{}
    try {
        if (Test-Path -LiteralPath $CacheFile) {
            $lines = [IO.File]::ReadAllLines($CacheFile)
            if ($lines.Count -gt 0 -and $lines[0] -eq "root`t$Root") {
                for ($i = 1; $i -lt $lines.Count; $i++) {
                    $cells = $lines[$i].Split("`t")
                    if ($cells.Count -eq 3) { $cache[$cells[0]] = @{ Ticks = $cells[1]; Words = $cells[2] } }
                }
            }
        }
    }
    catch { $cache = @{} }
    $cache
}

function Save-NameCache($Cache) {
    try {
        New-Item -ItemType Directory -Force $DataDir | Out-Null
        $lines = New-Object Collections.ArrayList
        [void]$lines.Add("root`t$Root")
        foreach ($key in $Cache.Keys) { [void]$lines.Add("$key`t$($Cache[$key].Ticks)`t$($Cache[$key].Words)") }
        [IO.File]::WriteAllLines($CacheFile, [string[]]$lines.ToArray())
    }
    catch { }   # the cache is only a speed-up
}

# Build the search index once, when the window opens
function Build-Index([string[]]$Folders, [bool]$ReadFiles) {
    $n = $Folders.Count
    $ix = @{
        Count = $n; Folders = $Folders; End = New-Object 'int[]' $n; Years = New-Object 'object[]' $n; Norm = New-Object 'string[]' $n
        Leaf = @{}; File = @{}; Vocab = @(); MatchMemo = @{}; IdfMemo = @{}; Position = @{}; FileFolders = 0; Scanned = 0
    }
    $depth = New-Object 'int[]' $n
    $parents = New-Object 'int[]' 40
    for ($i = 0; $i -lt $n; $i++) {
        $folder = $Folders[$i]
        $ix.Position[$folder] = $i
        $depth[$i] = @($folder -split '[\\/]').Count - 1
        $leafName = [IO.Path]::GetFileName($folder)
        $parentNorm = if ($depth[$i] -gt 0) { $ix.Norm[$parents[[math]::Min($depth[$i], 39)]] + '\' } else { '' }
        $ix.Norm[$i] = $parentNorm + (Get-Norm $leafName)
        $parents[[math]::Min($depth[$i] + 1, 39)] = $i
        $ix.Years[$i] = [string[]]@(Get-Years $folder)
        foreach ($word in @(Get-WordsCached $leafName)) { Add-Posting $ix.Leaf $word $i }
    }
    # last folder under each folder: folders come in tree order, so children follow their parent
    for ($i = $n - 1; $i -ge 0; $i--) {
        $j = $i + 1
        while ($j -lt $n -and $depth[$j] -gt $depth[$i]) { $j = $ix.End[$j] + 1 }
        $ix.End[$i] = $j - 1
    }
    if ($ReadFiles) {
        $cache = Read-NameCache
        $changed = $false
        for ($i = 0; $i -lt $n; $i++) {
            $folder = $Folders[$i]
            $path = Join-Path $Root $folder
            $ticks = ''
            try { $ticks = [string][IO.Directory]::GetLastWriteTimeUtc($path).Ticks } catch { continue }
            if ($cache.ContainsKey($folder) -and $cache[$folder].Ticks -eq $ticks) { $text = $cache[$folder].Words }
            else {
                $found = @{}
                try {
                    $count = 0
                    foreach ($file in [IO.Directory]::GetFiles($path)) {
                        foreach ($word in @(Get-WordsCached ([IO.Path]::GetFileNameWithoutExtension($file)))) { $found[$word] = $true }
                        if (++$count -ge 60) { break }
                    }
                }
                catch { }
                $text = (@($found.Keys | Sort-Object) -join ' ')
                $cache[$folder] = @{ Ticks = $ticks; Words = $text }
                $changed = $true
                $ix.Scanned++
                if ($ix.Scanned % 1000 -eq 0) { Write-Host "Reading file names: $($ix.Scanned) folders so far..." }
            }
            if ($text) { foreach ($word in ($text -split ' ')) { Add-Posting $ix.File $word $i } }
        }
        if ($changed) { Save-NameCache $cache }
    }
    $ix.Vocab = [string[]]@(@($ix.Leaf.Keys) + @($ix.File.Keys) | Select-Object -Unique)
    $ix
}

# Words you used before for a folder: word -> folder positions
function Get-PastMap($Ix, [object[]]$History) {
    $past = @{}
    foreach ($entry in $History) {
        if (-not $Ix.Position.ContainsKey($entry.Folder)) { continue }
        $i = $Ix.Position[$entry.Folder]
        foreach ($word in ($entry.Words -split ' ')) {
            if (-not $word) { continue }
            if (-not $past.ContainsKey($word)) { $past[$word] = @{} }
            $past[$word][$i] = $true
        }
    }
    $past
}

# Rare words count more than common ones
function Get-Idf($Ix, [string]$Word) {
    if ($Ix.IdfMemo.ContainsKey($Word)) { return $Ix.IdfMemo[$Word] }
    $df = 0
    if ($Ix.Leaf.ContainsKey($Word)) { $df += $Ix.Leaf[$Word].Count }
    if ($Ix.File.ContainsKey($Word)) { $df += $Ix.File[$Word].Count }
    $idf = [math]::Log(1 + $Ix.Count / (1 + $df))
    $Ix.IdfMemo[$Word] = $idf
    $idf
}

# Words in the index that equal the typed word (1.0) or share its beginning (0.5)
function Get-VocabMatches($Ix, [string]$Word) {
    if (-not $Ix.MatchMemo.ContainsKey($Word)) {
        $found = New-Object Collections.ArrayList
        foreach ($v in $Ix.Vocab) {
            if ($v -ceq $Word) { [void]$found.Add(@($v, 1.0)) }
            elseif (($Word.Length -ge 3 -and $v.StartsWith($Word, [StringComparison]::Ordinal)) -or ($v.Length -ge 3 -and $Word.StartsWith($v, [StringComparison]::Ordinal))) { [void]$found.Add(@($v, 0.5)) }
        }
        $Ix.MatchMemo[$Word] = $found
    }
    ,$Ix.MatchMemo[$Word]   # the comma keeps the list in one piece
}

# Score every folder that matches. Returns Folder and Score, best first. The year is the one typed, or the document date.
function Get-Ranking([string]$Text, [datetime]$Date, $Ix, $Past) {
    $words = @(Get-WordsCached $Text)
    $years = [string[]]@(Get-Years $Text)
    if ($years.Count -eq 0) { $years = [string[]]@($Date.Year) }
    $total = @{}
    foreach ($word in $words) {
        $best = @{}
        $variants = New-Object Collections.ArrayList
        [void]$variants.Add(@($word, 1.0))
        if ($script:Synonyms.ContainsKey($word)) { foreach ($other in $script:Synonyms[$word]) { [void]$variants.Add(@($other, 0.7)) } }
        foreach ($variant in $variants) {
            $q = $variant[0]; $factor = $variant[1]
            foreach ($match in (Get-VocabMatches $Ix $q)) {
                $k = $factor * $match[1] * (Get-Idf $Ix $match[0])
                if ($Ix.Leaf.ContainsKey($match[0])) {
                    foreach ($i in $Ix.Leaf[$match[0]]) {
                        $value = 4 * $k
                        if (-not $best.ContainsKey($i) -or $best[$i] -lt $value) { $best[$i] = $value }
                        $value = 2 * $k      # folders inside a matching folder
                        for ($j = $i + 1; $j -le $Ix.End[$i]; $j++) { if (-not $best.ContainsKey($j) -or $best[$j] -lt $value) { $best[$j] = $value } }
                    }
                }
                if ($Ix.File.ContainsKey($match[0])) {
                    $value = 1.5 * $k
                    foreach ($i in $Ix.File[$match[0]]) { if (-not $best.ContainsKey($i) -or $best[$i] -lt $value) { $best[$i] = $value } }
                }
            }
            if ($Past.ContainsKey($q)) {
                $value = 2 * $factor * (Get-Idf $Ix $q)
                foreach ($i in $Past[$q].Keys) { if (-not $best.ContainsKey($i) -or $best[$i] -lt $value) { $best[$i] = $value } }
            }
        }
        foreach ($i in $best.Keys) { if ($total.ContainsKey($i)) { $total[$i] += $best[$i] } else { $total[$i] = $best[$i] } }
    }
    $ranked = foreach ($i in $total.Keys) {
        $score = $total[$i]
        # Years only refine a folder that already matches a word
        if ($Ix.Years[$i].Count -gt 0) {
            if (@($Ix.Years[$i] | Where-Object { $years -contains $_ }).Count) { $score += 2 } else { $score = 0 }
        }
        if ($score -gt 0) { [pscustomobject]@{ Folder = $Ix.Folders[$i]; Score = [math]::Round($score, 3) } }
    }
    @($ranked | Sort-Object @{ Expression = 'Score'; Descending = $true }, Folder)
}

# Folders whose path contains every typed piece. Best guesses first. At most $Limit.
function Search-Folders([string]$Find, $Ix, [object[]]$Ranked, [int]$Limit = 200) {
    $terms = @((Get-Norm $Find) -split '\s+' | Where-Object { $_ })
    if (-not $terms.Count) { return @() }
    $score = @{}
    foreach ($item in $Ranked) { $score[$item.Folder] = $item.Score }
    $hits = foreach ($i in 0..($Ix.Count - 1)) {
        $norm = $Ix.Norm[$i]
        $ok = $true
        foreach ($term in $terms) { if ($norm.IndexOf($term, [StringComparison]::Ordinal) -lt 0) { $ok = $false; break } }
        if ($ok) { $folder = $Ix.Folders[$i]; [pscustomobject]@{ Folder = $folder; Score = $(if ($score.ContainsKey($folder)) { $score[$folder] } else { 0 }) } }
    }
    @($hits | Sort-Object @{ Expression = 'Score'; Descending = $true }, Folder | Select-Object -First $Limit)
}

function Get-CleanPart([string]$Text) {
    $clean = $Text -replace '[\\/:*?"<>|\x00-\x1f]', ' '
    ($clean.Trim() -replace '\s+', '-').Trim('-', '.')
}

# Example: 2026-12-25_Insurance_car-contract.pdf
function Get-FolderLabel([string]$Folder) {
    @($Folder -split '[\\/]' | Where-Object { $_ -notmatch '^[\d\W]+$' })[-1]
}

function Get-NewName([datetime]$Date, [string]$Folder, [string]$Text, [string]$Extension) {
    $label = Get-FolderLabel $Folder
    $parts = @($Date.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture), (Get-CleanPart "$label"), (Get-CleanPart $Text))
    (@($parts | Where-Object { $_ }) -join '_') + $Extension.ToLowerInvariant()
}

# Starting text: the current file name, unless it is meaningless (scan001, IMG_2041...)
function Get-StartText([string]$Path) {
    $name = [IO.Path]::GetFileNameWithoutExtension($Path) -replace '^\d{4}-\d\d-\d\d(?!\d)', ''
    $name = ($name -replace '[_\-\s]+', ' ').Trim()
    if ($name -match '^(scan|scanned|img|image|photo|doc|document|file|download)?[\s\d().]*$') { '' } else { $name }
}

# Starting date: a date like 2026-12-25 at the start of the name, or else the file's own date
function Get-StartDate([string]$Path) {
    $date = [datetime]::MinValue
    if ([IO.Path]::GetFileName($Path) -match '^\d{4}-\d\d-\d\d(?!\d)' -and
        [datetime]::TryParseExact($Matches[0], 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$date)) { return $date }
    [IO.File]::GetLastWriteTime($Path)
}

# ---------- Name style of the files already in a folder ----------

# Date layouts at the start of a name. In Format, ~ stands for the separator found in the name.
$DateStyles = @(
    @{ Regex = '^(?<y>(?:19|20)\d\d)(?<s>[-_. ])(?<m>\d\d)\k<s>(?<d>\d\d)(?!\d)'; Format = "yyyy'~'MM'~'dd"; Check = $true },
    @{ Regex = '^(?<y>(?:19|20)\d\d)(?<m>0[1-9]|1[0-2])(?<d>0[1-9]|[12]\d|3[01])(?!\d)'; Format = 'yyyyMMdd'; Check = $true },
    @{ Regex = '^(?<d>\d\d)(?<s>[-_. ])(?<m>\d\d)\k<s>(?<y>(?:19|20)\d\d)(?!\d)'; Format = "dd'~'MM'~'yyyy"; Check = $true },
    @{ Regex = '^(?<y>(?:19|20)\d\d)(?<s>[-_. ])(?<m>0[1-9]|1[0-2])(?!\d)'; Format = "yyyy'~'MM"; Check = $false },
    @{ Regex = '^(?<y>(?:19|20)\d\d)(?!\d)'; Format = 'yyyy'; Check = $false }
)

# Cut a file name (without extension) into: date layout, separators, folder label, words
function Get-NameParts([string]$Stem, [string]$Label) {
    $rest = $Stem -replace '\s*\(\d+\)$', ''     # ignore the (2) that this tool adds
    $format = ''
    $dateSep = ''
    foreach ($style in $DateStyles) {
        $m = [regex]::Match($rest, $style.Regex)
        if (-not $m.Success) { continue }
        $sep = if ($m.Groups['s'].Success) { $m.Groups['s'].Value } else { '' }
        $candidate = $style.Format.Replace('~', $sep)
        if ($style.Check) {
            $parsed = [datetime]::MinValue
            if (-not [datetime]::TryParseExact($m.Value, $candidate, [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$parsed)) { continue }
        }
        $format = $candidate
        $rest = $rest.Substring($m.Length)
        $run = [regex]::Match($rest, '^[-_. ]{1,3}')
        if ($run.Success) { $dateSep = $run.Value; $rest = $rest.Substring($run.Length) }
        break
    }
    $hasLabel = $false
    $labelText = ''
    $labelSep = ''
    if ($Label) {
        $body = (@($Label -split '-' | ForEach-Object { [regex]::Escape($_) }) -join '[-_. ]')
        $m = [regex]::Match($rest, "^(?<l>$body)(?<s>[-_. ]{1,3}|$)", 'IgnoreCase')
        if ($m.Success) {
            $hasLabel = $true
            $labelText = $m.Groups['l'].Value
            $labelSep = $m.Groups['s'].Value
            $rest = $rest.Substring($m.Length)
        }
    }
    $words = $rest.Trim()
    $wordSep = $null
    $case = $null
    if ($words) {
        $counts = [ordered]@{ '-' = 0; '_' = 0; ' ' = 0 }
        foreach ($ch in $words.ToCharArray()) { if ($counts.Contains([string]$ch)) { $counts[[string]$ch]++ } }
        $best = 0
        foreach ($key in $counts.Keys) { if ($counts[$key] -gt $best) { $best = $counts[$key]; $wordSep = $key } }
        $tokens = @($words -split '[-_ ]+' | Where-Object { $_ -cmatch '[A-Za-z]' })
        if ($tokens.Count) {
            if ($words -cnotmatch '[A-Z]') { $case = 'lower' }
            elseif (@($tokens | Where-Object { ([regex]::Match($_, '[A-Za-z]').Value) -cmatch '[A-Z]' }).Count -eq $tokens.Count) { $case = 'title' }
            else { $case = 'asis' }
        }
    }
    [pscustomobject]@{
        Format = $format; DateSep = $dateSep; HasLabel = $hasLabel; LabelText = $labelText; LabelSep = $labelSep
        WordSep = $wordSep; Case = $case
    }
}

# Most frequent value in a list. A tie goes to the value seen first (the newest file).
function Get-Mode([object[]]$Values, [string]$Default) {
    $seen = [ordered]@{}
    foreach ($value in $Values) { if ($null -ne $value) { if ($seen.Contains([string]$value)) { $seen[[string]$value]++ } else { $seen[[string]$value] = 1 } } }
    $best = $Default
    $top = 0
    foreach ($key in $seen.Keys) { if ($seen[$key] -gt $top) { $top = $seen[$key]; $best = $key } }
    $best
}

# Read the names in a folder and find their common style. Returns $null when there is no clear style.
# Needs at least 3 files that share the same layout, and at least 60% of the named files.
function Get-FolderStyle([string]$Folder) {
    try {
        $info = New-Object IO.DirectoryInfo (Join-Path $Root $Folder)
        $files = @($info.GetFiles() | Where-Object {
            -not ($_.Attributes -band ([IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System)) -and
            -not $_.Name.StartsWith('.') -and -not $_.Name.StartsWith('~$') -and $_.Name -notin 'desktop.ini', 'Thumbs.db'
        } | Sort-Object LastWriteTime -Descending | Select-Object -First 60)
    }
    catch { return $null }
    $label = Get-FolderLabel $Folder
    $parts = @($files | ForEach-Object { Get-NameParts ([IO.Path]::GetFileNameWithoutExtension($_.Name)) $label })
    if ($parts.Count -lt 3) { return $null }
    $groups = [ordered]@{}
    foreach ($part in $parts) {
        $key = "$($part.Format)|$($part.DateSep)|$($part.HasLabel)|$(if ($part.HasLabel) { $part.LabelSep })"
        if (-not $groups.Contains($key)) { $groups[$key] = New-Object System.Collections.ArrayList }
        [void]$groups[$key].Add($part)
    }
    $topKey = $null
    foreach ($key in $groups.Keys) { if (-not $topKey -or $groups[$key].Count -gt $groups[$topKey].Count) { $topKey = $key } }
    $group = @($groups[$topKey])
    if ($group.Count -lt 3 -or ($group.Count * 100) -lt ($parts.Count * 60)) { return $null }
    if (-not $group[0].Format -and -not $group[0].HasLabel) { return $null }   # nothing to copy
    [pscustomobject]@{
        Format    = $group[0].Format
        DateSep   = $group[0].DateSep
        HasLabel  = $group[0].HasLabel
        LabelText = Get-Mode @($group | ForEach-Object { $_.LabelText }) ''
        LabelSep  = $group[0].LabelSep
        WordSep   = Get-Mode @($group | ForEach-Object { $_.WordSep }) '-'
        Case      = Get-Mode @($group | ForEach-Object { $_.Case }) 'asis'
        Count     = $group.Count
        Total     = $parts.Count
    }
}

# Build a name in the style of the folder. Without a style, use the standard name.
function Get-StyledName($Style, [datetime]$Date, [string]$Folder, [string]$Text, [string]$Extension) {
    if (-not $Style) { return Get-NewName $Date $Folder $Text $Extension }
    $clean = ($Text -replace '[\\/:*?"<>|\x00-\x1f]', ' ').Trim()
    $tokens = @($clean -split '\s+' | Where-Object { $_ })
    $tokens = @($tokens | ForEach-Object {
        if ($Style.Case -eq 'lower') { $_.ToLowerInvariant() }
        elseif ($Style.Case -eq 'title') { $_.Substring(0, 1).ToUpperInvariant() + $_.Substring(1) }
        else { $_ }
    })
    $words = ($tokens -join $Style.WordSep).Trim('.', ' ')
    $dateText = if ($Style.Format) { $Date.ToString($Style.Format, [Globalization.CultureInfo]::InvariantCulture) } else { '' }
    $labelText = if ($Style.HasLabel) { $Style.LabelText } else { '' }
    $name = $dateText
    if ($dateText -and ($labelText -or $words)) { $name += $Style.DateSep }
    $name += $labelText
    if ($labelText -and $words) { $name += $(if ($Style.LabelSep) { $Style.LabelSep } else { '_' }) }
    $name += $words
    $name + $Extension.ToLowerInvariant()
}

# Check a name typed by hand. Returns a plain message, or nothing if the name is fine.
function Test-FileName([string]$Name) {
    if (-not $Name -or -not $Name.Trim()) { return 'The new name is empty.' }
    if ($Name -match '[\\/:*?"<>|\x00-\x1f]') { return 'The new name has a character Windows does not allow: \ / : * ? " < > |' }
    if ($Name -match '[. ]$') { return 'The new name cannot end with a dot or a space.' }
    if ([IO.Path]::GetFileNameWithoutExtension($Name) -match '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$') { return 'Windows does not allow this name.' }
}

function Read-History {
    if (Test-Path -LiteralPath $HistoryFile) {
        Import-Csv -LiteralPath $HistoryFile -Encoding UTF8 | Where-Object { $_.Root -eq $Root }
    }
}

# Move one file. If the name is taken, add (2), (3)... Never overwrite.
function Move-ToFolder([string]$Source, [string]$Folder, [string]$NewName, [string]$Text) {
    $NewName = $NewName.Trim()
    $problem = Test-FileName $NewName
    if ($problem) { throw $problem }
    $targetDir = Join-Path $Root $Folder
    if (-not (Test-Path -LiteralPath $targetDir -PathType Container)) { throw "Folder not found: $Folder" }
    $base = [IO.Path]::GetFileNameWithoutExtension($NewName)
    $ext = [IO.Path]::GetExtension($NewName)
    $target = Join-Path $targetDir $NewName
    for ($n = 2; Test-Path -LiteralPath $target; $n++) { $target = Join-Path $targetDir "$base ($n)$ext" }
    if ($target.Length -gt 250) { throw 'The full name is too long. Use fewer words.' }

    New-Item -ItemType Directory -Force $DataDir | Out-Null
    [IO.File]::Move($Source, $target)
    $entry = [pscustomobject]@{
        When = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); Root = $Root; Folder = $Folder
        Words = (@(Get-Words $Text) -join ' '); From = $Source; To = $target
    }
    try { $entry | Export-Csv -LiteralPath $HistoryFile -Append -NoTypeInformation -Encoding UTF8 }
    catch {
        [IO.File]::Move($target, $Source)
        throw 'The history file could not be written, so the file was put back. Close history.csv if it is open.'
    }
    $entry
}

function Undo-Move($Entry) {
    if (Test-Path -LiteralPath $Entry.From) { throw 'A file with the old name exists again. Nothing was changed.' }
    [IO.File]::Move($Entry.To, $Entry.From)
    # Forget this choice, so the tool does not learn from a mistake
    try {
        $keep = @(Import-Csv -LiteralPath $HistoryFile -Encoding UTF8 | Where-Object { $_.To -ne $Entry.To -or $_.When -ne $Entry.When })
        if ($keep.Count) { $keep | Export-Csv -LiteralPath $HistoryFile -NoTypeInformation -Encoding UTF8 }
        else { Set-Content -LiteralPath $HistoryFile -Value '"When","Root","Folder","Words","From","To"' -Encoding UTF8 }
        $true
    }
    catch { $false }
}

if ($NoWindow) { return }

# ---------- 2. Window ----------

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$script:queue = New-Object System.Collections.ArrayList
$script:done = New-Object System.Collections.Stack
Write-Host 'Reading your folders...'
$script:folders = @(Get-Folders $Root)
$script:history = @(Read-History)
if ($script:folders.Count -eq 0) { throw "No folders found in $Root" }
$clock = [Diagnostics.Stopwatch]::StartNew()
$script:ix = Build-Index $script:folders (-not $NoFileWords)
$script:past = Get-PastMap $script:ix $script:history
Write-Host "Ready: $($script:folders.Count) folders, index built in $([math]::Round($clock.Elapsed.TotalSeconds, 1)) s."
$script:styles = @{}       # name style found in each folder, read once per folder
$script:noMatch = $false
$script:picked = $null     # the folder you chose by hand for this file
$script:filling = $false   # true while the tool itself fills the list

$form = New-Object Windows.Forms.Form
$form.Text = "File tool - $Root"
$form.ClientSize = New-Object Drawing.Size(640, 520)
$form.FormBorderStyle = 'FixedSingle'
$form.MaximizeBox = $false
$form.StartPosition = 'CenterScreen'
$form.Font = New-Object Drawing.Font('Segoe UI', 10)
$form.AllowDrop = $true
$form.SuspendLayout()
$form.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96)   # keep the layout right on scaled screens
$form.AutoScaleMode = 'Dpi'

function Add-Control([string]$Type, [int]$X, [int]$Y, [int]$W, [int]$H, [string]$Text = '') {
    $control = New-Object "Windows.Forms.$Type"
    $control.SetBounds($X, $Y, $W, $H)
    if ($Text) { $control.Text = $Text }
    $form.Controls.Add($control)
    $control
}

$fileLabel = Add-Control Label 15 15 500 45 'Drop files here'
$openButton = Add-Control Button 525 15 100 32 'Open file'
$null = Add-Control Label 15 70 280 22 '1. What is it? (a few words)'
$textBox = Add-Control TextBox 15 94 440 28
$null = Add-Control Label 470 70 155 22 '2. Document date'
$datePicker = Add-Control DateTimePicker 470 94 155 28
$datePicker.Format = 'Custom'
$datePicker.CustomFormat = 'dd/MM/yyyy'
$null = Add-Control Label 15 135 300 22 '3. Folder - or search for one:'
$findBox = Add-Control TextBox 320 131 305 26
$folderList = Add-Control ListBox 15 159 610 210
$nameHeader = Add-Control Label 15 380 610 22 'New name'
$nameBox = Add-Control TextBox 15 404 610 28
$folderList.HorizontalScrollbar = $true
$fileButton = Add-Control Button 15 450 120 36 'File it'
$skipButton = Add-Control Button 145 450 100 36 'Skip'
$undoButton = Add-Control Button 255 450 120 36 'Undo last'
$statusLabel = Add-Control Label 15 492 610 24
foreach ($label in $fileLabel, $nameHeader, $statusLabel) { $label.UseMnemonic = $false }   # show '&' in names
$timer = New-Object Windows.Forms.Timer   # waits for a short pause in typing before searching
$timer.Interval = 250
$form.AcceptButton = $fileButton
$form.ResumeLayout($false)
$form.PerformLayout()

function Show-Error($Problem) {
    [void][Windows.Forms.MessageBox]::Show($form, $Problem.Exception.Message, 'Not done')
}

function Test-Ready {
    [bool]($script:queue.Count -gt 0 -and $folderList.SelectedIndex -ge 0 -and (Get-CleanPart $textBox.Text) -and $nameBox.Text.Trim())
}

function Get-CachedStyle([string]$Folder) {
    if (-not $script:styles.ContainsKey($Folder)) { $script:styles[$Folder] = Get-FolderStyle $Folder }
    $script:styles[$Folder]
}

function Update-Name {
    $haveWords = [bool](Get-CleanPart $textBox.Text)
    $haveFolder = $script:queue.Count -gt 0 -and $folderList.SelectedIndex -ge 0
    $suggestion = ''
    $header = 'New name'
    if ($script:queue.Count -gt 0 -and $haveWords -and $haveFolder) {
        $folder = [string]$folderList.SelectedItem
        $style = Get-CachedStyle $folder
        $suggestion = Get-StyledName $style $datePicker.Value $folder $textBox.Text ([IO.Path]::GetExtension($script:queue[0]))
        $header = if ($style) { "New name: style of $($style.Count) files in this folder (you can edit it)" }
                  else { 'New name: standard style, no clear pattern here (you can edit it)' }
    }
    elseif ($script:queue.Count -gt 0) {
        $header = if (-not $haveWords) { 'File it is grey: type a few words in box 1.' } elseif ($script:noMatch) { 'No folder found: use the search box above the list.' } else { 'File it is grey: click a folder in the list (box 3).' }
    }
    $nameHeader.Text = $header
    if ($nameBox.Text -ne $suggestion) { $nameBox.Text = $suggestion }
    $fileButton.Enabled = Test-Ready
}

# Fill the folder list: your search if there is one, else the 40 best guesses. Preselect the best match, unless you chose a folder by hand.
function Update-Folders {
    $timer.Stop()
    $ranked = @(Get-Ranking $textBox.Text $datePicker.Value $script:ix $script:past)
    $find = $findBox.Text.Trim()
    $shown = if ($find) { @(Search-Folders $find $script:ix $ranked) } else { @($ranked | Select-Object -First 40) }
    $script:filling = $true
    $folderList.BeginUpdate()
    $folderList.Items.Clear()
    foreach ($item in $shown) { [void]$folderList.Items.Add($item.Folder) }
    if ($script:picked -and $folderList.Items.IndexOf($script:picked) -lt 0) { [void]$folderList.Items.Add($script:picked) }
    if ($script:picked) { $folderList.SelectedIndex = $folderList.Items.IndexOf($script:picked) }
    elseif ($shown.Count -and ($find -or $shown[0].Score -gt 0)) { $folderList.SelectedIndex = 0 }
    $folderList.EndUpdate()
    $script:filling = $false
    $script:noMatch = ($shown.Count -eq 0)
    Update-Name
}

function Show-NextFile {
    $has = $script:queue.Count -gt 0
    $script:picked = $null
    foreach ($control in $textBox, $findBox, $datePicker, $folderList, $nameBox, $openButton, $skipButton) { $control.Enabled = $has }
    $undoButton.Enabled = $script:done.Count -gt 0
    if ($has) {
        $path = $script:queue[0]
        $fileLabel.Text = "$([IO.Path]::GetFileName($path))`n$($script:queue.Count) file(s) waiting"
        $start = Get-StartDate $path
        if ($start -ge $datePicker.MinDate -and $start -le $datePicker.MaxDate) { $datePicker.Value = $start }
        $findBox.Text = ''
        $textBox.Text = Get-StartText $path
        [void]$textBox.Focus()
    }
    else {
        $fileLabel.Text = 'Drop files here'
        $findBox.Text = ''
        $textBox.Text = ''
    }
    Update-Folders
}

$form.Add_DragEnter({
    if ($_.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) { $_.Effect = 'Copy' }
})
$form.Add_DragDrop({
    $wasEmpty = $script:queue.Count -eq 0
    $ignored = 0
    foreach ($path in $_.Data.GetData([Windows.Forms.DataFormats]::FileDrop)) {
        if ((Test-Path -LiteralPath $path -PathType Leaf) -and -not $script:queue.Contains($path)) { [void]$script:queue.Add($path) }
        else { $ignored++ }
    }
    $statusLabel.Text = if ($ignored) { "$ignored item(s) ignored: folders, or files already waiting." } else { '' }
    if ($wasEmpty) { Show-NextFile }
    elseif ($script:queue.Count) { $fileLabel.Text = "$([IO.Path]::GetFileName($script:queue[0]))`n$($script:queue.Count) file(s) waiting" }
})
$textBox.Add_TextChanged({ $timer.Stop(); $timer.Start() })
$findBox.Add_TextChanged({ $timer.Stop(); $timer.Start() })
$timer.Add_Tick({ Update-Folders })
$nameBox.Add_TextChanged({ $fileButton.Enabled = Test-Ready })
$datePicker.Add_ValueChanged({ Update-Folders })
$folderList.Add_SelectedIndexChanged({
    if (-not $script:filling) { $script:picked = [string]$folderList.SelectedItem; Update-Name }
})
# Clicking the folder that is already selected also counts as choosing it
$folderList.Add_Click({ if ($folderList.SelectedIndex -ge 0) { $script:picked = [string]$folderList.SelectedItem } })
$openButton.Add_Click({ try { Invoke-Item -LiteralPath $script:queue[0] } catch { Show-Error $_ } })
$skipButton.Add_Click({ $script:queue.RemoveAt(0); $statusLabel.Text = 'Skipped. The file was not touched.'; Show-NextFile })
$fileButton.Add_Click({
    if ($timer.Enabled) {   # you clicked while the list was still catching up with your typing
        Update-Folders
        $statusLabel.Text = 'The suggestion just updated. Check the folder and name, then click File it again.'
        return
    }
    try {
        $entry = Move-ToFolder $script:queue[0] ([string]$folderList.SelectedItem) $nameBox.Text.Trim() $textBox.Text
        $script:done.Push($entry)
        $script:history += $entry
        $script:styles.Remove($entry.Folder)
        $script:past = Get-PastMap $script:ix $script:history
        $script:queue.RemoveAt(0)
        $statusLabel.Text = "Filed: $([IO.Path]::GetFileName($entry.To))"
        Show-NextFile
    }
    catch { Show-Error $_ }
})
$undoButton.Add_Click({
    try {
        $forgotten = Undo-Move $script:done.Peek()
        $entry = $script:done.Pop()
        $script:history = @($script:history | Where-Object { $_ -ne $entry })
        $script:styles.Remove($entry.Folder)
        $script:past = Get-PastMap $script:ix $script:history
        $script:queue.Insert(0, $entry.From)
        $statusLabel.Text = if ($forgotten) { 'Undone. The file is back in its old place.' } else { 'Undone. The log could not be updated: is it open?' }
        Show-NextFile
    }
    catch { Show-Error $_ }
})

Show-NextFile
[void]$form.ShowDialog()
