<#
.SYNOPSIS
    Analyzes an email header file and produces a spam, authentication and security report, focusing on Exchange Online and Microsoft 365 headers.

.DESCRIPTION
    Reads raw internet headers (or a full .eml message) from a file, or header text piped on the
    pipeline, and parses them according to RFC 5322, including folded (multi-line) header fields and
    repeated fields such as Received and Authentication-Results.

    The report covers:
    - Authentication: SPF, DKIM, DMARC, composite authentication (compauth), ARC, Received-SPF and DKIM-Signature details
    - Exchange Online Protection filtering: SCL, BCL, PCL, X-Forefront-Antispam-Report, X-Microsoft-Antispam and mailbox delivery
    - Defender for Office 365: Safe Attachments, Safe Links and ATP message properties
    - Transport (mail flow) rules
    - General message properties: sender addresses, subject, message IDs and encoded-word decoding
    - The Received chain: hop order, servers, IP addresses (IPv4 and IPv6), timestamps and per-hop delays
    - An overall verdict with risk factors and recommendations

    Output can be shown on the console (default) or written as a plain-text, HTML or JSON file.
    All header content written to the HTML report is HTML-encoded, and control characters are removed
    from console and text output, because email headers are controlled by the sender.

    Runs on Windows PowerShell 5.1 and PowerShell 7 or later on Windows, Linux and macOS.

.PARAMETER HeaderFilePath
    Path to a text file containing raw email headers, or a full .eml file. Relative paths are resolved
    against the current location. Wildcards are treated literally.

.PARAMETER HeaderText
    Raw header text supplied on the pipeline (for example Get-Content -Raw header.txt | .\email-header-report.ps1,
    or text copied with Get-Clipboard). Only the header block is analyzed.

.PARAMETER ShowDetails
    Show additional technical details and explanations for each header. The common -Verbose parameter
    has the same effect.

.PARAMETER ShowRawHeaders
    Include the raw (unfolded) header values in the report. Implies -ShowDetails.

.PARAMETER OutputFormat
    Report format: Console (default), Text, HTML or JSON.

.PARAMETER OutputPath
    Path of the report file. Required for Text; optional for HTML and JSON (defaults to
    email-header-report.html or email-header-report.json in the current directory). If an existing
    folder is given, the default file name is used inside it. Parent folders are created.
    Relative paths are resolved against the current location.

.PARAMETER NoBrowser
    Do not open the HTML report in the default browser.

.PARAMETER PassThru
    Return the analysis result object to the pipeline.

.EXAMPLE
    .\email-header-report.ps1 -HeaderFilePath "C:\temp\email_header.txt"
    Analyzes the header content from email_header.txt and shows the report on the console.

.EXAMPLE
    .\email-header-report.ps1 -HeaderFilePath .\message.eml -ShowDetails -ShowRawHeaders
    Analyzes the headers of a saved .eml message with detailed output and raw header values.

.EXAMPLE
    .\email-header-report.ps1 -HeaderFilePath .\header.txt -OutputFormat HTML -OutputPath .\reports\header.html -NoBrowser
    Writes an HTML report without opening a browser.

.EXAMPLE
    Get-Clipboard -Raw | .\email-header-report.ps1 -OutputFormat JSON -PassThru
    Analyzes header text on the clipboard (Windows), writes email-header-report.json and returns the result object.

.LINK
    https://github.com/directorcia/Office365/wiki/Email-Header-Report-Tool

.LINK
    https://github.com/directorcia/Office365/blob/master/email-header-report.ps1

.LINK
    https://learn.microsoft.com/en-us/microsoft-365/security/office-365-security/message-headers-eop-mdo

.NOTES
    Author: CIAOPS
    Version: 2.0
    Last Modified: 2026-12-19
    Requires PowerShell 5.1 or later.
#>

#Requires -Version 5.1
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console diagnostic tool; coloured host output is the intended user interface.')]
[CmdletBinding(DefaultParameterSetName = 'File')]
param(
    [Parameter(Position = 0, ParameterSetName = 'File')]
    [Alias('Path', 'LiteralPath')]
    [string]$HeaderFilePath,

    [Parameter(ValueFromPipeline = $true, ParameterSetName = 'Text')]
    [AllowEmptyString()]
    [string]$HeaderText,

    [Parameter()]
    [switch]$ShowDetails,

    [Parameter()]
    [switch]$ShowRawHeaders,

    [Parameter()]
    [ValidateSet('Console', 'Text', 'HTML', 'JSON')]
    [string]$OutputFormat = 'Console',

    [Parameter()]
    [string]$OutputPath,

    [Parameter()]
    [switch]$NoBrowser,

    [Parameter()]
    [switch]$PassThru
)

begin {
    Set-StrictMode -Version 3.0
    $script:ScriptVersion = '2.0'
    $script:PipelineChunks = [System.Collections.Generic.List[string]]::new()
}

process {
    if ($PSCmdlet.ParameterSetName -eq 'Text' -and $PSBoundParameters.ContainsKey('HeaderText') -and $null -ne $HeaderText) {
        $script:PipelineChunks.Add($HeaderText)
    }
}

end {

#region Helpers

function Test-IsWindowsPlatform {
    return [System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT
}

function Test-IsMacOSPlatform {
    if (Test-IsWindowsPlatform) { return $false }
    return (Test-Path -LiteralPath '/System/Library/CoreServices/SystemVersion.plist')
}

function Resolve-UserPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

function ConvertTo-SafeDisplayText {
    # Removes terminal control characters (including ANSI escape sequences) from untrusted header text.
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $clean = [regex]::Replace($Text, "`e\][^`a`e]*(?:`a|`e\\)", '')
    $clean = [regex]::Replace($clean, "`e[\[\]()#;?]*(?:[0-9]{1,4}(?:;[0-9]{0,4})*)?[0-9A-PR-TZcf-nq-uy=><~]", '')
    $clean = [regex]::Replace($clean, '[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]', '')
    return $clean
}

function ConvertTo-HtmlSafeText {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    return [System.Net.WebUtility]::HtmlEncode((ConvertTo-SafeDisplayText -Text $Text))
}

function ConvertFrom-EncodedWord {
    # Decodes RFC 2047 encoded-words (for example =?utf-8?B?...?=) in unstructured header values.
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )
    if ([string]::IsNullOrEmpty($Text)) { return $Text }
    if ($Text -notmatch '=\?[^?]+\?[bBqQ]\?[^?]*\?=') { return $Text }

    $pattern = '(?:=\?[^?]+\?[bBqQ]\?[^?]*\?=\s+)+(?==\?)|(?<encoded>=\?(?<charset>[^?\s]+)\?(?<enc>[bBqQ])\?(?<data>[^?\s]*)\?=)'
    $evaluator = {
        param($m)
        if (-not $m.Groups['encoded'].Success) { return '' }
        try {
            $charsetName = $m.Groups['charset'].Value -replace '\*.*$', ''
            $encoding = [System.Text.Encoding]::GetEncoding($charsetName)
            $data = $m.Groups['data'].Value
            if ($m.Groups['enc'].Value -match '^[bB]$') {
                $bytes = [Convert]::FromBase64String($data)
            }
            else {
                $list = [System.Collections.Generic.List[byte]]::new()
                $i = 0
                while ($i -lt $data.Length) {
                    $ch = $data[$i]
                    if ($ch -eq '_') { $list.Add(0x20); $i++ }
                    elseif ($ch -eq '=' -and $i + 2 -lt $data.Length) {
                        $list.Add([Convert]::ToByte($data.Substring($i + 1, 2), 16)); $i += 3
                    }
                    else { $list.Add([byte][char]$ch); $i++ }
                }
                $bytes = $list.ToArray()
            }
            return $encoding.GetString($bytes)
        }
        catch {
            return $m.Value
        }
    }
    return [regex]::Replace($Text, $pattern, $evaluator)
}

function ConvertFrom-EmailHeaderText {
    # Parses an RFC 5322 header block into ordered header objects (Name, Value, Raw, Line).
    # Handles CRLF, LF and CR line endings, folded fields, repeated fields, obsolete folding
    # with blank continuation lines, mbox "From " separators and a leading UTF-8 BOM.
    [CmdletBinding()]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Content
    )

    $headers = [System.Collections.Generic.List[object]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()
    $result = [pscustomobject]@{
        Headers       = $headers
        Warnings      = $warnings
        HasBody       = $false
        HeaderLineEnd = 'LF'
    }
    if ([string]::IsNullOrEmpty($Content)) { return $result }

    if ($Content[0] -eq [char]0xFEFF) { $Content = $Content.Substring(1) }
    if ($Content.Contains("`r`n")) { $result.HeaderLineEnd = 'CRLF' }
    elseif ($Content.Contains("`r")) { $result.HeaderLineEnd = 'CR' }

    $normalized = $Content -replace "`r`n", "`n" -replace "`r", "`n"
    $lines = $normalized -split "`n"

    $current = $null
    $lineNumber = 0
    foreach ($line in $lines) {
        $lineNumber++
        if ($lineNumber -eq 1 -and $line -match '^From \S') { continue }
        if ($lineNumber -le 3 -and $line -match '^Microsoft Mail Internet Headers Version') { continue }

        if ($line -match '^[ \t]*$') {
            # A whitespace-only line between folded lines is obsolete folding; a truly empty line ends the header block.
            if ($null -ne $current -and $line.Length -gt 0 -and $lineNumber -lt $lines.Count -and $lines[$lineNumber] -match '^[ \t]+\S') {
                $current.Parts.Add($line.Trim())
                continue
            }
            $result.HasBody = ($lineNumber -lt $lines.Count)
            break
        }

        if ($line -match '^[ \t]') {
            if ($null -eq $current) {
                $warnings.Add("Line ${lineNumber}: continuation line before any header field was ignored.")
                continue
            }
            $current.Parts.Add($line.Trim())
            continue
        }

        $m = [regex]::Match($line, '^([^:\s]+)\s*:(.*)$')
        if (-not $m.Success) {
            $warnings.Add("Line ${lineNumber}: malformed header line ignored: $($line.Trim())")
            $current = $null
            continue
        }

        $current = [pscustomobject]@{
            Name  = $m.Groups[1].Value
            Parts = [System.Collections.Generic.List[string]]::new()
            Line  = $lineNumber
        }
        $current.Parts.Add($m.Groups[2].Value.Trim())
        $headers.Add($current)
    }

    $final = [System.Collections.Generic.List[object]]::new()
    foreach ($h in $headers) {
        $value = (@($h.Parts | Where-Object { $_ -ne '' }) -join ' ')
        $value = ($value -replace '[ \t]{2,}', ' ').Trim()
        $final.Add([pscustomobject]@{
                Name  = $h.Name
                Value = $value
                Line  = $h.Line
            })
    }
    $result.Headers = $final
    return $result
}

function Get-HeaderFieldValue {
    # Returns the values of all header fields with the given name (case-insensitive), in file order.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Headers,

        [Parameter(Mandatory = $true)]
        [string]$Name
    )
    $found = [System.Collections.Generic.List[string]]::new()
    foreach ($h in $Headers) {
        if ($h.Name -ieq $Name) { $found.Add([string]$h.Value) }
    }
    foreach ($item in $found) { $item }
}

function Get-FirstHeaderFieldValue {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$Headers,

        [Parameter(Mandatory = $true)]
        [string]$Name
    )
    $values = @(Get-HeaderFieldValue -Headers $Headers -Name $Name)
    if ($values.Count -gt 0) { return $values[0] }
    return $null
}

function Split-SemicolonPart {
    # Splits on ';' outside parentheses and quoted strings.
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )
    $parts = [System.Collections.Generic.List[string]]::new()
    if ([string]::IsNullOrEmpty($Text)) { foreach ($item in $parts) { $item } }
    $sb = [System.Text.StringBuilder]::new()
    $depth = 0
    $inQuote = $false
    foreach ($ch in $Text.ToCharArray()) {
        if ($ch -eq '"') { $inQuote = -not $inQuote }
        elseif (-not $inQuote -and $ch -eq '(') { $depth++ }
        elseif (-not $inQuote -and $ch -eq ')' -and $depth -gt 0) { $depth-- }
        if ($ch -eq ';' -and $depth -eq 0 -and -not $inQuote) {
            $parts.Add($sb.ToString().Trim())
            [void]$sb.Clear()
        }
        else {
            [void]$sb.Append($ch)
        }
    }
    if ($sb.Length -gt 0) { $parts.Add($sb.ToString().Trim()) }
    foreach ($item in $parts) { $item }
}

function ConvertFrom-TagList {
    # Parses tag=value lists such as DKIM-Signature and ARC-Seal into an ordered hashtable (lower-case keys).
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )
    $tags = [ordered]@{}
    foreach ($part in (Split-SemicolonPart -Text $Text)) {
        $m = [regex]::Match($part, '^\s*([A-Za-z][A-Za-z0-9_-]*)\s*=\s*(.*)$', 'Singleline')
        if ($m.Success) {
            $key = $m.Groups[1].Value.ToLowerInvariant()
            if (-not $tags.Contains($key)) {
                $tags[$key] = ($m.Groups[2].Value -replace '\s+', '').Trim()
            }
        }
    }
    return $tags
}

function ConvertFrom-KeyValueList {
    # Parses key:value lists such as X-Forefront-Antispam-Report (split on ';') keeping values as-is.
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text,

        [string]$Separator = ';'
    )
    $pairs = [System.Collections.Generic.List[object]]::new()
    if ([string]::IsNullOrEmpty($Text)) { foreach ($item in $pairs) { $item } }
    foreach ($part in ($Text -split [regex]::Escape($Separator))) {
        $m = [regex]::Match($part, '^\s*([^:]+):(.*)$')
        if ($m.Success) {
            $pairs.Add([pscustomobject]@{ Key = $m.Groups[1].Value.Trim(); Value = $m.Groups[2].Value.Trim() })
        }
        elseif ($part.Trim() -ne '') {
            $pairs.Add([pscustomobject]@{ Key = $part.Trim(); Value = '' })
        }
    }
    foreach ($item in $pairs) { $item }
}

function ConvertFrom-AuthenticationResultHeader {
    # Parses an Authentication-Results or ARC-Authentication-Results header (RFC 8601).
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Value,

        [string]$HeaderName = 'Authentication-Results'
    )

    $segments = @(Split-SemicolonPart -Text $Value)
    $authServId = $null
    $instance = $null
    $methods = [System.Collections.Generic.List[object]]::new()
    $index = 0

    if ($HeaderName -ieq 'ARC-Authentication-Results' -and $segments.Count -gt 0) {
        $im = [regex]::Match($segments[0], '^\s*i\s*=\s*(\d+)\s*$')
        if ($im.Success) {
            $instance = [int]$im.Groups[1].Value
            $index = 1
        }
    }

    if ($index -lt $segments.Count) {
        $first = $segments[$index]
        $mm = [regex]::Match($first, '(?:^|\s)([A-Za-z][A-Za-z0-9_-]*(?:/\d+)?)\s*=\s*([A-Za-z][A-Za-z0-9_-]*)')
        if ($mm.Success -and $mm.Index -gt 0) {
            $authServId = $first.Substring(0, $mm.Index).Trim()
            $first = $first.Substring($mm.Index).Trim()
            $segments[$index] = $first
        }
        elseif (-not $mm.Success) {
            $authServId = $first.Trim()
            $index++
        }
        if ($authServId) { $authServId = ($authServId -replace '\s+\d+$', '').Trim() }
    }

    for ($i = $index; $i -lt $segments.Count; $i++) {
        $seg = $segments[$i]
        if ($seg -eq '') { continue }
        $mm = [regex]::Match($seg, '^([A-Za-z][A-Za-z0-9_-]*)(?:/(\d+))?\s*=\s*([A-Za-z][A-Za-z0-9_-]*)(.*)$', 'Singleline')
        if (-not $mm.Success) { continue }
        $properties = [ordered]@{}
        $comment = $null
        $rest = $mm.Groups[4].Value
        foreach ($pm in [regex]::Matches($rest, '([A-Za-z][A-Za-z0-9_.-]*)\s*=\s*("(?:[^"\\]|\\.)*"|[^\s;()]+)')) {
            $pk = $pm.Groups[1].Value.ToLowerInvariant()
            if (-not $properties.Contains($pk)) {
                $properties[$pk] = $pm.Groups[2].Value.Trim('"')
            }
        }
        $cm = [regex]::Match($rest, '\(([^)]*)\)')
        if ($cm.Success) { $comment = $cm.Groups[1].Value.Trim() }
        $methods.Add([pscustomobject]@{
                Method     = $mm.Groups[1].Value.ToLowerInvariant()
                Result     = $mm.Groups[3].Value.ToLowerInvariant()
                Properties = $properties
                Comment    = $comment
                Segment    = $seg
            })
    }

    return [pscustomobject]@{
        HeaderName = $HeaderName
        AuthServId = $authServId
        Instance   = $instance
        Methods    = $methods.ToArray()
        Raw        = $Value
    }
}

function Get-AuthenticationMethod {
    param(
        [Parameter(Mandatory = $true)]
        [AllowNull()]
        [object]$AuthResult,

        [Parameter(Mandatory = $true)]
        [string]$Method
    )
    $found = [System.Collections.Generic.List[object]]::new()
    if ($null -eq $AuthResult) { foreach ($item in $found) { $item } }
    foreach ($m in @($AuthResult.Methods)) {
        if ($m.Method -ieq $Method) { $found.Add($m) }
    }
    foreach ($item in $found) { $item }
}

function Get-EmailAddressFromHeader {
    # Extracts the addr-spec from "Display Name <user@example.com>", "<user@example.com>" or "user@example.com".
    # Returns an empty string for a null return-path (<>) or when no address is present.
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Value
    )
    if ([string]::IsNullOrWhiteSpace($Value)) { return '' }
    $angle = [regex]::Matches($Value, '<([^<>]*)>')
    if ($angle.Count -gt 0) {
        return $angle[$angle.Count - 1].Groups[1].Value.Trim()
    }
    $bare = [regex]::Match($Value, '[^\s<>@,;"]+@[^\s<>@,;"]+')
    if ($bare.Success) { return $bare.Value.Trim().TrimEnd('.') }
    return ''
}

function Get-EmailDomain {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Address
    )
    if ([string]::IsNullOrWhiteSpace($Address)) { return '' }
    $at = $Address.LastIndexOf('@')
    if ($at -lt 0 -or $at -eq $Address.Length - 1) { return '' }
    return $Address.Substring($at + 1).Trim().TrimEnd('>').ToLowerInvariant()
}

function ConvertFrom-MailDate {
    # Parses an RFC 5322 date-time (optionally followed by a comment or obsolete zone name).
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $t = $Text.Trim()
    $t = [regex]::Replace($t, '\([^)]*\)', ' ')
    $t = ($t -replace '\s+', ' ').Trim()
    $t = [regex]::Replace($t, '^(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*,?\s*', '', 'IgnoreCase')
    $zones = @{ 'UT' = '+0000'; 'UTC' = '+0000'; 'GMT' = '+0000'; 'Z' = '+0000'; 'EST' = '-0500'; 'EDT' = '-0400'; 'CST' = '-0600'; 'CDT' = '-0500'; 'MST' = '-0700'; 'MDT' = '-0600'; 'PST' = '-0800'; 'PDT' = '-0700' }
    $zm = [regex]::Match($t, '\s([A-Za-z]{1,3})$')
    if ($zm.Success) {
        $z = $zm.Groups[1].Value.ToUpperInvariant()
        if ($zones.ContainsKey($z)) { $t = $t.Substring(0, $zm.Index) + ' ' + $zones[$z] }
        else { $t = $t.Substring(0, $zm.Index) }
    }
    $t = [regex]::Replace($t, '\s[A-IK-Za-ik-z]$', ' +0000')
    $t = [regex]::Replace($t, '(\d{1,2}:\d{2}(?::\d{2})?)\s*([+-]\d{2}):?(\d{2})', '$1 $2$3')

    $formats = [string[]]@(
        'd MMM yyyy HH:mm:ss zzz', 'd MMM yyyy HH:mm zzz', 'd MMM yyyy HH:mm:ss', 'd MMM yyyy HH:mm',
        'd MMM yy HH:mm:ss zzz', 'd MMM yy HH:mm zzz'
    )
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    $style = [System.Globalization.DateTimeStyles]::AllowWhiteSpaces
    foreach ($f in $formats) {
        $dto = [datetimeoffset]::MinValue
        if ([datetimeoffset]::TryParseExact($t, $f, $culture, $style, [ref]$dto)) {
            if ($f -notmatch 'zzz') {
                return [pscustomobject]@{ Timestamp = [datetimeoffset]::new($dto.DateTime, [timespan]::Zero); HasZone = $false }
            }
            return [pscustomobject]@{ Timestamp = $dto; HasZone = $true }
        }
    }
    $dto = [datetimeoffset]::MinValue
    if ([datetimeoffset]::TryParse($t, $culture, $style, [ref]$dto)) {
        return [pscustomobject]@{ Timestamp = $dto; HasZone = ($t -match '[+-]\d{4}$') }
    }
    return $null
}

function Get-IPAddressFromText {
    # Returns the first valid IPv4 or IPv6 address found in text (brackets, IPv6: prefix tolerated).
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    foreach ($m in [regex]::Matches($Text, '(?:IPv6:)?([0-9A-Fa-f]{0,4}(?::[0-9A-Fa-f]{0,4}){2,7}|(?:\d{1,3}\.){3}\d{1,3})')) {
        $candidate = $m.Groups[1].Value
        $addr = $null
        if ([System.Net.IPAddress]::TryParse($candidate, [ref]$addr)) {
            if ($candidate.Contains(':')) { return $candidate.ToLowerInvariant() }
            $octets = @($candidate -split '\.' | Where-Object { [int]$_ -gt 255 })
            if ($octets.Count -eq 0) { return $candidate }
        }
    }
    return $null
}

function ConvertFrom-ReceivedHeader {
    # Parses one Received header into from/by/with/id/for/IP/timestamp fields.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Value
    )
    $hop = [pscustomobject]@{
        From      = $null
        FromHelo  = $null
        By        = $null
        With      = $null
        Id        = $null
        For       = $null
        IP        = $null
        DateText  = $null
        Timestamp = $null
        HasZone   = $false
        Raw       = $Value
    }

    # Split off the date at the last semicolon that is outside comments.
    $depth = 0
    $splitAt = -1
    for ($i = 0; $i -lt $Value.Length; $i++) {
        $ch = $Value[$i]
        if ($ch -eq '(') { $depth++ }
        elseif ($ch -eq ')' -and $depth -gt 0) { $depth-- }
        elseif ($ch -eq ';' -and $depth -eq 0) { $splitAt = $i }
    }
    $clause = $Value
    if ($splitAt -ge 0) {
        $clause = $Value.Substring(0, $splitAt)
        $hop.DateText = $Value.Substring($splitAt + 1).Trim()
    }
    else {
        # Malformed Received header without ';': look for a date at the end anyway.
        $dm = [regex]::Match($Value, '((?:[A-Za-z]{3,9},?\s+)?\d{1,2}\s+[A-Za-z]{3}\s+\d{2,4}\s+\d{1,2}:\d{2}.*)$')
        if ($dm.Success) {
            $hop.DateText = $dm.Groups[1].Value.Trim()
            $clause = $Value.Substring(0, $dm.Index)
        }
    }

    if ($hop.DateText) {
        $parsed = ConvertFrom-MailDate -Text $hop.DateText
        if ($null -ne $parsed) {
            $hop.Timestamp = $parsed.Timestamp
            $hop.HasZone = $parsed.HasZone
        }
    }

    $m = [regex]::Match($clause, '(?:^|\s)from\s+(.+?)(?=\s+by\s|\s+with\s|\s+via\s|\s+id\s|\s+for\s|$)', 'IgnoreCase, Singleline')
    if ($m.Success) {
        $fromPart = $m.Groups[1].Value.Trim()
        $hop.From = $fromPart
        $hm = [regex]::Match($fromPart, '^([^\s(\[]+)')
        if ($hm.Success) { $hop.FromHelo = $hm.Groups[1].Value }
        $hop.IP = Get-IPAddressFromText -Text $fromPart
    }
    $m = [regex]::Match($clause, '(?:^|\s)by\s+([^\s(;]+)', 'IgnoreCase')
    if ($m.Success) { $hop.By = $m.Groups[1].Value }
    $m = [regex]::Match($clause, '(?:^|\s)with\s+([^\s(;]+)', 'IgnoreCase')
    if ($m.Success) { $hop.With = $m.Groups[1].Value.Trim() }
    $m = [regex]::Match($clause, '(?:^|\s)id\s+([^\s(;]+)', 'IgnoreCase')
    if ($m.Success) { $hop.Id = $m.Groups[1].Value }
    $m = [regex]::Match($clause, '(?:^|\s)for\s+<?([^\s>;]+)>?', 'IgnoreCase')
    if ($m.Success) { $hop.For = $m.Groups[1].Value }
    return $hop
}

function Get-ReceivedHopChain {
    # Builds the hop chain in chronological order (oldest first) and computes per-hop delays.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$ReceivedValues
    )
    $hops = [System.Collections.Generic.List[object]]::new()
    $values = @($ReceivedValues)
    # Received headers are prepended, so the last one in the file is the earliest hop.
    for ($i = $values.Count - 1; $i -ge 0; $i--) {
        $hops.Add((ConvertFrom-ReceivedHeader -Value $values[$i]))
    }

    $chain = [System.Collections.Generic.List[object]]::new()
    $previous = $null
    $n = 0
    foreach ($h in $hops) {
        $n++
        $delay = $null
        $note = $null
        if ($null -ne $h.Timestamp -and $null -ne $previous) {
            $delay = [math]::Round(($h.Timestamp - $previous).TotalSeconds, 1)
            if ($delay -lt 0) { $note = 'Negative delay (clock skew or reordered headers)' }
        }
        elseif ($null -eq $h.Timestamp) {
            $note = 'Timestamp missing or unparseable'
        }
        $chain.Add([pscustomobject]@{
                Hop          = $n
                From         = $h.FromHelo
                FromDetail   = $h.From
                IP           = $h.IP
                By           = $h.By
                With         = $h.With
                Id           = $h.Id
                For          = $h.For
                DateText     = $h.DateText
                TimestampUtc = $(if ($null -ne $h.Timestamp) { $h.Timestamp.ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss') + ' UTC' } else { $null })
                DelaySeconds = $delay
                Note         = $note
                Raw          = $h.Raw
            })
        if ($null -ne $h.Timestamp) { $previous = $h.Timestamp }
    }

    $total = $null
    $stamped = @($chain | Where-Object { $null -ne $_.TimestampUtc })
    if ($stamped.Count -ge 2) {
        $first = [datetime]::ParseExact($stamped[0].TimestampUtc.Replace(' UTC', ''), 'yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
        $last = [datetime]::ParseExact($stamped[-1].TimestampUtc.Replace(' UTC', ''), 'yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
        $total = [math]::Round(($last - $first).TotalSeconds, 1)
    }
    $maxDelay = $null
    $delays = @($chain | Where-Object { $null -ne $_.DelaySeconds } | ForEach-Object { $_.DelaySeconds })
    if ($delays.Count -gt 0) { $maxDelay = ($delays | Measure-Object -Maximum).Maximum }

    return [pscustomobject]@{
        Hops              = $chain.ToArray()
        TotalDelaySeconds = $total
        MaxDelaySeconds   = $maxDelay
    }
}

function ConvertTo-IntOrNull {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $n = 0
    if ([int]::TryParse($Text.Trim(), [System.Globalization.NumberStyles]::AllowLeadingSign, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) {
        return $n
    }
    return $null
}

function Format-ReportItem {
    param(
        [Parameter(Mandatory = $true)][string]$Section,
        [Parameter(Mandatory = $true)][string]$Name,
        [AllowNull()][AllowEmptyString()][string]$Result,
        [ValidateSet('Good', 'Bad', 'Warn', 'Info', 'Neutral')][string]$Status = 'Info',
        [AllowNull()][AllowEmptyString()][string]$Description = '',
        [AllowNull()][AllowEmptyString()][string]$Reference = '',
        [AllowNull()][AllowEmptyString()][string]$Details = '',
        [AllowNull()][AllowEmptyString()][string]$Raw = ''
    )
    if ($null -eq $Result) { $Result = '' }
    return [pscustomobject]@{
        Section     = $Section
        Name        = $Name
        Result      = (ConvertTo-SafeDisplayText -Text $Result)
        Status      = $Status
        Description = $Description
        Reference   = $Reference
        Details     = (ConvertTo-SafeDisplayText -Text $Details)
        Raw         = (ConvertTo-SafeDisplayText -Text $Raw)
    }
}

function Get-AuthenticationStatus {
    param([AllowNull()][string]$Result)
    if ([string]::IsNullOrEmpty($Result)) { return 'Info' }
    switch -Regex ($Result.ToLowerInvariant()) {
        '^(pass|bestguesspass)$' { return 'Good' }
        '^(fail|permerror|policy)$' { return 'Bad' }
        '^(softfail|temperror|softpass)$' { return 'Warn' }
        default { return 'Neutral' }
    }
}

function Get-SclStatus {
    param([AllowNull()][object]$Scl)
    if ($null -eq $Scl) { return 'Info' }
    if ($Scl -eq -1 -or ($Scl -ge 0 -and $Scl -le 1)) { return 'Good' }
    if ($Scl -ge 2 -and $Scl -le 4) { return 'Warn' }
    if ($Scl -ge 5) { return 'Bad' }
    return 'Neutral'
}

function Get-SclDescription {
    param([AllowNull()][object]$Scl, [string]$RawValue)
    if ($null -eq $Scl) { return "SCL value '$RawValue' is not a number." }
    switch ($Scl) {
        -1 { return 'Trusted sender or spam filtering skipped (bypasses most spam filtering).' }
        0 { return 'Not spam (message determined to be clean by the content filter).' }
        1 { return 'Not spam (message determined to be clean by the content filter).' }
        { $_ -ge 2 -and $_ -le 4 } { return 'Low spam probability (content filter determined some suspicion).' }
        5 { return 'Spam (typically delivered to the Junk Email folder).' }
        6 { return 'Spam with high probability (typically delivered to the Junk Email folder).' }
        { $_ -ge 7 -and $_ -le 8 } { return 'High confidence spam (typically delivered to Junk Email or quarantined).' }
        9 { return 'High confidence spam (typically quarantined or moved to Junk Email).' }
        default { return "SCL value '$RawValue' is outside the usual range of -1 to 9." }
    }
}

function Get-EmailHeaderAnalysis {
    # Builds the full analysis result object from raw header/message text.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Content,

        [string]$Source = ''
    )

    $parsed = ConvertFrom-EmailHeaderText -Content $Content
    $headers = @($parsed.Headers)
    $warnings = [System.Collections.Generic.List[string]]::new()
    foreach ($w in @($parsed.Warnings)) { $warnings.Add($w) }
    $items = [System.Collections.Generic.List[object]]::new()
    $risk = [System.Collections.Generic.List[string]]::new()
    $positive = [System.Collections.Generic.List[string]]::new()
    $neutral = [System.Collections.Generic.List[string]]::new()

    if ($headers.Count -eq 0) {
        $warnings.Add('No email header fields were found in the input.')
    }

    # ---------------- Authentication ----------------
    $sec = 'Authentication'
    $arValues = @(Get-HeaderFieldValue -Headers $headers -Name 'Authentication-Results')
    $arParsed = @($arValues | ForEach-Object { ConvertFrom-AuthenticationResultHeader -Value $_ -HeaderName 'Authentication-Results' })
    $primary = $null
    foreach ($ar in $arParsed) {
        if ($ar.AuthServId -and $ar.AuthServId -match '(?i)(microsoft\.com|outlook\.com|protection\.outlook)') { $primary = $ar; break }
    }
    if ($null -eq $primary) {
        foreach ($ar in $arParsed) {
            if (@($ar.Methods | Where-Object { $_.Method -eq 'compauth' }).Count -gt 0) { $primary = $ar; break }
        }
    }
    if ($null -eq $primary -and $arParsed.Count -gt 0) { $primary = $arParsed[0] }

    $authSummary = [ordered]@{ SPF = $null; DKIM = @(); DMARC = $null; CompAuth = $null; CompAuthReason = $null; ARC = $null; AuthServId = $null }
    if ($null -ne $primary) {
        $authSummary.AuthServId = $primary.AuthServId
        $label = 'Authentication-Results'
        if ($arParsed.Count -gt 1) { $label = "Authentication-Results ($($arParsed.Count) found, using the Microsoft 365 result where identifiable)" }
        $items.Add((Format-ReportItem -Section $sec -Name $label -Result $(if ($primary.AuthServId) { $primary.AuthServId } else { 'Present' }) -Status Info -Description 'Authentication results recorded by the receiving system.' -Raw $primary.Raw))

        $spfList = @(Get-AuthenticationMethod -AuthResult $primary -Method 'spf')
        if ($spfList.Count -gt 0) {
            $spf = $spfList[0]
            $authSummary.SPF = $spf.Result
            $desc = switch ($spf.Result) {
                'pass' { 'Sender IP authorized by the SPF record.' }
                'fail' { 'Sender IP NOT authorized by the SPF record. High risk.' }
                'softfail' { 'SPF record suggests the IP is not authorized, but not a definitive failure.' }
                'neutral' { 'SPF record makes no assertion about the IP.' }
                'none' { 'No SPF record found for the sender domain.' }
                'temperror' { 'Temporary DNS error during SPF lookup.' }
                'permerror' { 'Permanent error in the SPF record (for example a syntax error or too many DNS lookups).' }
                default { "Unknown SPF result: $($spf.Result)" }
            }
            $det = @()
            if ($spf.Properties.Contains('smtp.mailfrom')) { $det += "smtp.mailfrom=$($spf.Properties['smtp.mailfrom'])" }
            if ($spf.Comment) { $det += $spf.Comment }
            $items.Add((Format-ReportItem -Section $sec -Name 'SPF' -Result $spf.Result.ToUpperInvariant() -Status (Get-AuthenticationStatus -Result $spf.Result) -Description $desc -Reference 'RFC 7208 - https://www.rfc-editor.org/rfc/rfc7208' -Details ($det -join '; ')))
            if ($spf.Result -eq 'pass') { $positive.Add('SPF Pass') }
            elseif ($spf.Result -eq 'fail') { $risk.Add('SPF Fail') }
            elseif ($spf.Result -eq 'softfail') { $neutral.Add('SPF Softfail') }
            else { $neutral.Add("SPF $($spf.Result)") }
        }
        else { $neutral.Add('SPF result not present') }

        $dkimList = @(Get-AuthenticationMethod -AuthResult $primary -Method 'dkim')
        $dkimResults = [System.Collections.Generic.List[string]]::new()
        if ($dkimList.Count -gt 0) {
            foreach ($dkim in $dkimList) {
                $dkimResults.Add($dkim.Result)
                $desc = switch ($dkim.Result) {
                    'pass' { 'DKIM signature verified successfully.' }
                    'fail' { 'DKIM signature verification FAILED. High risk if DMARC is not aligned.' }
                    'policy' { 'Message failed a DKIM policy check.' }
                    'neutral' { 'DKIM signature present but not validated (for example key unavailable).' }
                    'temperror' { 'Temporary error during DKIM validation.' }
                    'permerror' { 'Permanent error in the DKIM signature or key (for example key syntax).' }
                    'none' { 'Message was not signed with DKIM.' }
                    default { "Unknown DKIM result: $($dkim.Result)" }
                }
                $det = @()
                foreach ($k in @('header.d', 'header.s', 'header.i', 'header.b')) {
                    if ($dkim.Properties.Contains($k)) { $det += "$k=$($dkim.Properties[$k])" }
                }
                $name = 'DKIM'
                if ($dkim.Properties.Contains('header.d')) { $name = "DKIM ($($dkim.Properties['header.d']))" }
                $items.Add((Format-ReportItem -Section $sec -Name $name -Result $dkim.Result.ToUpperInvariant() -Status (Get-AuthenticationStatus -Result $dkim.Result) -Description $desc -Reference 'RFC 6376 - https://www.rfc-editor.org/rfc/rfc6376' -Details ($det -join '; ')))
            }
            $authSummary.DKIM = $dkimResults.ToArray()
            if ($dkimResults -contains 'pass') { $positive.Add('DKIM Pass') }
            elseif ($dkimResults -contains 'fail') { $risk.Add('DKIM Fail') }
            else { $neutral.Add("DKIM $($dkimResults[0])") }
        }
        else { $neutral.Add('DKIM result not present') }

        $dmarcList = @(Get-AuthenticationMethod -AuthResult $primary -Method 'dmarc')
        if ($dmarcList.Count -gt 0) {
            $dmarc = $dmarcList[0]
            $authSummary.DMARC = $dmarc.Result
            $desc = switch ($dmarc.Result) {
                'pass' { 'Message passes DMARC alignment and policy.' }
                'fail' { 'Message FAILS DMARC (neither SPF nor DKIM passed and aligned). The domain policy (quarantine/reject) may have been applied or overridden.' }
                'bestguesspass' { 'No DMARC record found, but the message appears legitimate based on Microsoft heuristics.' }
                'none' { 'No DMARC record found for the sender domain.' }
                'temperror' { 'Temporary error during DMARC evaluation.' }
                'permerror' { 'Permanent error in the DMARC record (for example syntax).' }
                default { "Unknown DMARC result: $($dmarc.Result)" }
            }
            $det = @()
            foreach ($k in @('action', 'header.from', 'p', 'pct')) {
                if ($dmarc.Properties.Contains($k)) { $det += "$k=$($dmarc.Properties[$k])" }
            }
            $items.Add((Format-ReportItem -Section $sec -Name 'DMARC' -Result $dmarc.Result.ToUpperInvariant() -Status (Get-AuthenticationStatus -Result $dmarc.Result) -Description $desc -Reference 'RFC 7489 - https://www.rfc-editor.org/rfc/rfc7489' -Details ($det -join '; ')))
            if ($dmarc.Result -eq 'pass') { $positive.Add('DMARC Pass') }
            elseif ($dmarc.Result -eq 'fail') {
                $risk.Add('DMARC Fail')
                if ($dmarc.Properties.Contains('action') -and $dmarc.Properties['action'] -notin @('none', '')) {
                    $risk.Add("DMARC action=$($dmarc.Properties['action'])")
                }
            }
            elseif ($dmarc.Result -eq 'bestguesspass') { $positive.Add('DMARC BestGuessPass') }
            else { $neutral.Add("DMARC $($dmarc.Result)") }
        }
        else { $neutral.Add('DMARC result not present') }

        $compList = @(Get-AuthenticationMethod -AuthResult $primary -Method 'compauth')
        if ($compList.Count -gt 0) {
            $comp = $compList[0]
            $authSummary.CompAuth = $comp.Result
            $reason = ''
            if ($comp.Properties.Contains('reason')) { $reason = $comp.Properties['reason']; $authSummary.CompAuthReason = $reason }
            $reasonText = switch ($reason) {
                '000' { 'Message failed explicit authentication (compauth fail).' }
                '001' { 'Implicit authentication failed (sender domain did not publish authentication records).' }
                '002' { 'Sender/domain pair is explicitly prohibited from sending spoofed mail.' }
                '010' { 'Message failed DMARC and the domain policy is reject or quarantine.' }
                '1xx' { 'Message passed implicit or explicit authentication.' }
                default { '' }
            }
            $desc = switch ($comp.Result) {
                'pass' { 'Composite authentication passed.' }
                'fail' { 'Composite authentication FAILED. Indicates potential spoofing.' }
                'softpass' { 'Composite authentication soft pass (often accepted but treated with lower confidence).' }
                'none' { 'No composite authentication result.' }
                default { "Unknown composite authentication result: $($comp.Result)" }
            }
            if ($reason) { $desc = "$desc Reason: $reason. $reasonText".Trim() }
            $items.Add((Format-ReportItem -Section $sec -Name 'Composite Auth (CompAuth)' -Result $comp.Result.ToUpperInvariant() -Status (Get-AuthenticationStatus -Result $comp.Result) -Description $desc))
            if ($comp.Result -eq 'fail') { $risk.Add('CompAuth Fail') }
            elseif ($comp.Result -eq 'pass') { $positive.Add('CompAuth Pass') }
        }

        $arcList = @(Get-AuthenticationMethod -AuthResult $primary -Method 'arc')
        if ($arcList.Count -gt 0) {
            $authSummary.ARC = $arcList[0].Result
        }
    }
    else {
        $items.Add((Format-ReportItem -Section $sec -Name 'Authentication-Results' -Result 'NOT FOUND' -Status Warn -Description 'No Authentication-Results header found. This is unusual for Exchange Online.'))
        $neutral.Add('Authentication-Results header missing')
    }

    # ARC chain
    $arcSeals = @(Get-HeaderFieldValue -Headers $headers -Name 'ARC-Seal')
    $arcArs = @(Get-HeaderFieldValue -Headers $headers -Name 'ARC-Authentication-Results')
    $arcChain = $null
    if ($arcSeals.Count -gt 0 -or $arcArs.Count -gt 0 -or $authSummary.ARC) {
        $sealInfo = [System.Collections.Generic.List[object]]::new()
        foreach ($s in $arcSeals) {
            $tags = ConvertFrom-TagList -Text $s
            $sealInfo.Add([pscustomobject]@{
                    Instance = $(if ($tags.Contains('i')) { ConvertTo-IntOrNull -Text $tags['i'] } else { $null })
                    CV       = $(if ($tags.Contains('cv')) { $tags['cv'].ToLowerInvariant() } else { $null })
                    Domain   = $(if ($tags.Contains('d')) { $tags['d'] } else { $null })
                })
        }
        $latest = $null
        foreach ($si in $sealInfo) {
            if ($null -eq $latest -or ($null -ne $si.Instance -and $null -ne $latest.Instance -and $si.Instance -gt $latest.Instance)) { $latest = $si }
        }
        $cv = $null
        if ($null -ne $latest) { $cv = $latest.CV }
        $arcResult = $authSummary.ARC
        if (-not $arcResult -and $cv) { $arcResult = $cv }
        $arcChain = [pscustomobject]@{ Seals = $sealInfo.ToArray(); AuthenticationResultsCount = $arcArs.Count; LatestCV = $cv; Result = $arcResult }
        $status = 'Neutral'
        $desc = 'ARC preserves authentication results across forwarding or mailing lists.'
        if ($arcResult -eq 'pass') { $status = 'Good'; $desc = 'ARC chain validated. Authentication results from before forwarding can be trusted.' }
        elseif ($arcResult -eq 'fail') { $status = 'Warn'; $desc = 'ARC chain validation FAILED. Forwarded authentication results cannot be trusted.' }
        elseif ($arcResult -eq 'none') { $status = 'Neutral'; $desc = 'No prior ARC chain was present (cv=none) or ARC was not evaluated.' }
        $resText = $(if ($arcResult) { $arcResult.ToUpperInvariant() } else { 'PRESENT' })
        $items.Add((Format-ReportItem -Section $sec -Name 'ARC (Authenticated Received Chain)' -Result $resText -Status $status -Description $desc -Reference 'RFC 8617 - https://www.rfc-editor.org/rfc/rfc8617' -Details "ARC-Seal headers: $($arcSeals.Count); ARC-Authentication-Results headers: $($arcArs.Count); latest cv: $cv"))
        if ($arcResult -eq 'pass' -and $null -ne $primary -and $authSummary.DMARC -eq 'fail') {
            $neutral.Add('ARC Pass (message may have been forwarded)')
        }
        foreach ($aav in $arcArs) {
            $aap = ConvertFrom-AuthenticationResultHeader -Value $aav -HeaderName 'ARC-Authentication-Results'
            $summaryParts = @($aap.Methods | Where-Object { $_.Method -in @('spf', 'dkim', 'dmarc', 'compauth') } | ForEach-Object { "$($_.Method)=$($_.Result)" })
            $inst = $(if ($null -ne $aap.Instance) { "i=$($aap.Instance)" } else { '' })
            $items.Add((Format-ReportItem -Section $sec -Name "ARC-Authentication-Results $inst".Trim() -Result $(if ($summaryParts.Count -gt 0) { $summaryParts -join '; ' } else { 'Present' }) -Status Info -Description $(if ($aap.AuthServId) { "Recorded by $($aap.AuthServId)." } else { '' }) -Raw $aav))
        }
    }

    # DKIM-Signature details
    $dkimSigs = @(Get-HeaderFieldValue -Headers $headers -Name 'DKIM-Signature')
    $sigIndex = 0
    foreach ($sig in $dkimSigs) {
        $sigIndex++
        $tags = ConvertFrom-TagList -Text $sig
        $det = @()
        foreach ($k in @('d', 's', 'a', 'c', 'i')) {
            if ($tags.Contains($k)) { $det += "$k=$($tags[$k])" }
        }
        $domain = $(if ($tags.Contains('d')) { $tags['d'] } else { 'unknown domain' })
        $items.Add((Format-ReportItem -Section $sec -Name "DKIM-Signature #$sigIndex" -Result $domain -Status Info -Description 'Domain (d=), selector (s=), algorithm (a=) and canonicalization (c=) of the signature.' -Details ($det -join '; ') -Raw $sig))
    }

    # Received-SPF
    $rspf = @(Get-HeaderFieldValue -Headers $headers -Name 'Received-SPF')
    foreach ($rv in $rspf) {
        $rm = [regex]::Match($rv, '^\s*([A-Za-z]+)')
        $rres = $(if ($rm.Success) { $rm.Groups[1].Value } else { 'Unknown' })
        $ipm = [regex]::Match($rv, '(?i)client-ip\s*=\s*([^\s;]+)')
        $ip = $null
        if ($ipm.Success) { $ip = Get-IPAddressFromText -Text $ipm.Groups[1].Value }
        $items.Add((Format-ReportItem -Section $sec -Name 'Received-SPF' -Result $rres.ToUpperInvariant() -Status (Get-AuthenticationStatus -Result $rres) -Description 'Result of an SPF check recorded by a receiving MTA.' -Details $(if ($ip) { "client-ip=$ip" } else { '' }) -Raw $rv))
    }

    # ---------------- Spam filtering ----------------
    $sec = 'Spam Filtering'
    $sclRaw = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-MS-Exchange-Organization-SCL'
    $ffRaw = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-Forefront-Antispam-Report'
    $ffPairs = @(ConvertFrom-KeyValueList -Text $ffRaw)
    $sclSource = 'X-MS-Exchange-Organization-SCL'
    if ($null -eq $sclRaw) {
        foreach ($p in $ffPairs) {
            if ($p.Key -ieq 'SCL' -and $p.Value -ne '') { $sclRaw = $p.Value; $sclSource = 'X-Forefront-Antispam-Report (SCL)'; break }
        }
    }
    $sclInt = ConvertTo-IntOrNull -Text $sclRaw
    if ($null -ne $sclRaw) {
        $display = $(if ($null -ne $sclInt) { "$sclInt" } else { $sclRaw })
        $items.Add((Format-ReportItem -Section $sec -Name 'SCL (Spam Confidence Level)' -Result $display -Status (Get-SclStatus -Scl $sclInt) -Description (Get-SclDescription -Scl $sclInt -RawValue $sclRaw) -Reference 'https://learn.microsoft.com/en-us/defender-office-365/anti-spam-spam-confidence-level-scl-about' -Details "Source: $sclSource. Scale: -1 to 9 (higher = more spam-like)."))
        if ($null -eq $sclInt) {
            $warnings.Add("Could not parse SCL value '$sclRaw' as an integer.")
            $neutral.Add("SCL value '$sclRaw' not numeric")
        }
        elseif ($sclInt -ge 9) { $risk.Add("SCL=$sclInt (High confidence spam)") }
        elseif ($sclInt -ge 5) { $risk.Add("SCL=$sclInt (Spam)") }
        elseif ($sclInt -ge 2) { $neutral.Add("SCL=$sclInt (Low spam probability)") }
        elseif ($sclInt -ge -1) { $positive.Add("SCL=$sclInt (Not spam / trusted)") }
        else { $neutral.Add("SCL=$sclInt (unusual value)") }
    }
    else {
        $items.Add((Format-ReportItem -Section $sec -Name 'SCL (Spam Confidence Level)' -Result 'NOT FOUND' -Status Neutral -Description 'Neither X-MS-Exchange-Organization-SCL nor an SCL value in X-Forefront-Antispam-Report was found.'))
        $neutral.Add('SCL not found')
    }

    if ($null -ne $ffRaw) {
        foreach ($p in $ffPairs) {
            $key = $p.Key.ToUpperInvariant()
            $value = $p.Value
            $vu = $value.ToUpperInvariant()
            $name = "Forefront: $key"
            $desc = ''
            $status = 'Info'
            switch ($key) {
                'CIP' { $name = 'Forefront: Connecting IP (CIP)'; $desc = 'IP address of the server that connected to Microsoft 365.'; $ip = Get-IPAddressFromText -Text $value; if ($ip) { $value = $ip } }
                'CTRY' { $name = 'Forefront: Country (CTRY)'; $desc = 'Source country/region code of the connecting IP.' }
                'LANG' { $name = 'Forefront: Language (LANG)'; $desc = 'Language the message was written in.' }
                'SCL' {
                    $name = 'Forefront: SCL'
                    $desc = 'Spam confidence level recorded by the anti-spam filter (can differ from the final SCL).'
                    $status = Get-SclStatus -Scl (ConvertTo-IntOrNull -Text $value)
                }
                'SRV' {
                    $name = 'Forefront: Service (SRV)'
                    $desc = 'Informational only: indicates the message was analyzed further.'
                }
                'IPV' {
                    $name = 'Forefront: IP Verdict (IPV)'
                    $desc = switch ($vu) {
                        'NLI' { 'IP address was not on any IP reputation list.' }
                        'CAL' { 'IP address was skipped by spam filtering (connection filter allow).' }
                        'NLA' { 'Informational: the message originated in the recipient domain.' }
                        default { "IP verdict: $value" }
                    }
                }
                'SFV' {
                    $name = 'Forefront: Spam Filter Verdict (SFV)'
                    $desc = switch ($vu) {
                        'SPM' { 'Message was marked as spam by content filtering.' }
                        'NSPM' { 'Message was marked as non-spam by content filtering.' }
                        'SKS' { 'Message was marked as spam before content filtering (mail flow rule or IP block list).' }
                        'SKN' { 'Message was marked as non-spam before content filtering (for example by a mail flow rule or safe sender).' }
                        'SKB' { 'Message was released from quarantine or moved from Junk to Inbox.' }
                        'BLK' { 'Message was blocked (blocked sender).' }
                        'SFE' { 'Filtering was skipped and the message was allowed.' }
                        'SFP' { 'Filtering was skipped and the message was marked as phish by the tenant allow/block list.' }
                        default { "Spam filtering verdict: $value" }
                    }
                    if ($vu -in @('SPM', 'SKS', 'BLK', 'SFP')) { $status = 'Bad' }
                    elseif ($vu -in @('NSPM', 'SKN', 'SFE')) { $status = 'Good' }
                }
                'H' { $name = 'Forefront: HELO/EHLO (H)'; $desc = 'HELO or EHLO string of the connecting mail server.' }
                'PTR' { $name = 'Forefront: PTR Record (PTR)'; $desc = 'PTR (reverse DNS) record of the connecting IP address.' }
                'CAT' {
                    $name = 'Forefront: Category (CAT)'
                    $desc = switch ($vu) {
                        'BULK' { 'Bulk mail.' }
                        'DIMP' { 'Domain impersonation.' }
                        'UIMP' { 'User impersonation.' }
                        'GIMP' { 'Mailbox intelligence based impersonation.' }
                        'SPOOF' { 'Spoofing.' }
                        'SPM' { 'Spam.' }
                        'HSPM' { 'High confidence spam.' }
                        'PHSH' { 'Phishing.' }
                        'HPHSH' { 'High confidence phishing.' }
                        'HPHISH' { 'High confidence phishing.' }
                        'MALW' { 'Malware.' }
                        'AMP' { 'Anti-malware.' }
                        'SAP' { 'Safe Attachments.' }
                        'OSPM' { 'Outbound spam.' }
                        'FTBP' { 'Mail flow rule (transport rule).' }
                        'INTOS' { 'Intra-organization spoof.' }
                        'NONE' { 'No specific category assigned (filtering policy not applied).' }
                        default { "Category: $value" }
                    }
                    if ($vu -in @('SPM', 'HSPM', 'PHSH', 'HPHSH', 'HPHISH', 'MALW', 'AMP', 'SPOOF', 'DIMP', 'UIMP', 'GIMP', 'OSPM')) { $status = 'Bad' }
                    elseif ($vu -eq 'BULK') { $status = 'Warn' }
                }
                'SFTY' {
                    $name = 'Forefront: Safety (SFTY)'
                    $phishMap = @{ '9.19' = 'Domain impersonation'; '9.20' = 'User impersonation'; '9.25' = 'Suspicious brand impersonation' }
                    $desc = $(if ($phishMap.ContainsKey($value)) { "Message was identified as phishing: $($phishMap[$value])." } else { 'Safety tip or phishing detection information.' })
                    if ($value -like '9.*') { $status = 'Bad' }
                }
                'SFS' { $name = 'Forefront: Spam Rules (SFS)'; $desc = 'Spam filter rule identifiers that matched (informational).' }
                'DIR' {
                    $name = 'Forefront: Direction (DIR)'
                    $desc = switch ($vu) { 'INB' { 'Inbound message to the organization.' } 'OUT' { 'Outbound message from the organization.' } 'INT' { 'Internal message.' } default { "Direction: $value" } }
                }
                default { $desc = 'Other anti-spam report field.' }
            }
            $displayValue = $(if ($value -eq '') { '(empty)' } else { $value })
            $items.Add((Format-ReportItem -Section $sec -Name $name -Result $displayValue -Status $status -Description $desc -Raw $ffRaw))
            if ($key -eq 'SFS' -and $value -match '\(\d+\)') {
                $ruleIds = @([regex]::Matches($value, '\((\d+)\)') | ForEach-Object { $_.Groups[1].Value })
                $items.Add((Format-ReportItem -Section $sec -Name 'Forefront: Spam Rule IDs' -Result ($ruleIds -join ', ') -Status Info -Description "$($ruleIds.Count) rule identifier(s) listed."))
            }
            if ($key -eq 'CAT') {
                if ($vu -in @('SPM', 'HSPM')) { $risk.Add("Forefront CAT:$vu (Spam)") }
                elseif ($vu -in @('PHSH', 'HPHSH', 'HPHISH')) { $risk.Add("Forefront CAT:$vu (Phishing)") }
                elseif ($vu -in @('MALW', 'AMP', 'SAP')) { $risk.Add("Forefront CAT:$vu (Malware)") }
                elseif ($vu -in @('SPOOF', 'DIMP', 'UIMP', 'GIMP')) { $risk.Add("Forefront CAT:$vu (Spoof/Impersonation)") }
                elseif ($vu -eq 'BULK') { $neutral.Add('Forefront CAT:BULK') }
            }
            if ($key -eq 'SFV' -and $vu -in @('SPM', 'SKS', 'BLK', 'SFP')) { $risk.Add("Forefront SFV:$vu") }
            if ($key -eq 'SFTY' -and $value -like '9.*') { $risk.Add("Forefront SFTY:$value (Phishing)") }
        }
    }

    # X-Microsoft-Antispam: BCL, PCL
    $msAnti = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-Microsoft-Antispam'
    $bcl = $null
    $pcl = $null
    if ($null -ne $msAnti) {
        $bm = [regex]::Match($msAnti, '(?i)\bBCL\s*:\s*(-?\d+)')
        if ($bm.Success) { $bcl = ConvertTo-IntOrNull -Text $bm.Groups[1].Value }
        $pm = [regex]::Match($msAnti, '(?i)\bPCL\s*:\s*(-?\d+)')
        if ($pm.Success) { $pcl = ConvertTo-IntOrNull -Text $pm.Groups[1].Value }
    }
    if ($null -eq $bcl) {
        foreach ($p in $ffPairs) { if ($p.Key -ieq 'BCL') { $bcl = ConvertTo-IntOrNull -Text $p.Value } }
    }
    if ($null -ne $bcl) {
        $bclStatus = $(if ($bcl -le 3) { 'Good' } elseif ($bcl -le 6) { 'Warn' } else { 'Bad' })
        $bclDesc = $(if ($bcl -eq 0) { 'Message is not from a bulk sender.' } elseif ($bcl -le 3) { 'Bulk sender that generates few complaints.' } elseif ($bcl -le 7) { 'Bulk sender that generates a mixed number of complaints.' } else { 'Bulk sender that generates a high number of complaints.' })
        $items.Add((Format-ReportItem -Section $sec -Name 'BCL (Bulk Complaint Level)' -Result "$bcl" -Status $bclStatus -Description $bclDesc -Reference 'https://learn.microsoft.com/en-us/defender-office-365/anti-spam-bulk-complaint-level-bcl-about' -Raw $msAnti))
        if ($bcl -ge 7) { $neutral.Add("BCL=$bcl (High bulk complaints)") }
    }
    if ($null -ne $pcl) {
        $items.Add((Format-ReportItem -Section $sec -Name 'PCL (Phishing Confidence Level)' -Result "$pcl" -Status $(if ($pcl -ge 4) { 'Warn' } else { 'Info' }) -Description 'Legacy phishing confidence level (present on older messages).' -Raw $msAnti))
    }
    if ($null -ne $msAnti) {
        $items.Add((Format-ReportItem -Section $sec -Name 'X-Microsoft-Antispam' -Result 'Present' -Status Info -Description 'Microsoft anti-spam diagnostic header.' -Raw $msAnti))
    }

    # ATP message properties
    $atp = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-MS-Exchange-AtpMessageProperties'
    if ($null -ne $atp) {
        foreach ($prop in ($atp -split '\|')) {
            $tp = $prop.Trim()
            if ($tp -eq '') { continue }
            switch -Regex ($tp) {
                '^SA' { $items.Add((Format-ReportItem -Section $sec -Name 'ATP: Safe Attachments' -Result $tp -Status Info -Description 'Message processed by Safe Attachments.')) }
                '^SL' { $items.Add((Format-ReportItem -Section $sec -Name 'ATP: Safe Links' -Result $tp -Status Info -Description 'Message processed by Safe Links.')) }
                '^HVE' { $items.Add((Format-ReportItem -Section $sec -Name 'ATP: High Volume Email' -Result 'DETECTED' -Status Warn -Description 'Message flagged as high volume email.')) }
                default { $items.Add((Format-ReportItem -Section $sec -Name 'ATP Property' -Result $tp -Status Info)) }
            }
        }
    }

    # Mailbox delivery
    $delivery = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-Microsoft-Antispam-Mailbox-Delivery'
    $deliveryDestText = 'Unknown'
    $deliveryDest = $null
    if ($null -ne $delivery) {
        $dm = [regex]::Match($delivery, '(?i)\bdest\s*:\s*([A-Za-z]+)')
        if ($dm.Success) {
            $deliveryDest = $dm.Groups[1].Value.ToUpperInvariant()
            $destDescription = switch ($deliveryDest) {
                'I' { 'Delivered to the Inbox.' }
                'J' { 'Delivered to the Junk Email folder.' }
                'D' { 'Deleted (for example by a mail flow rule or malware filter).' }
                'Q' { 'Quarantined.' }
                'C' { 'Custom folder.' }
                'S' { 'Skipped (for example a public folder or other non-mailbox recipient).' }
                default { "Destination: $deliveryDest" }
            }
            $deliveryDestText = switch ($deliveryDest) {
                'I' { 'Inbox' } 'J' { 'Junk Email folder' } 'D' { 'Deleted' } 'Q' { 'Quarantined' } 'C' { 'Custom folder' } 'S' { 'Skipped' } default { "Unknown ($deliveryDest)" }
            }
            $destStatus = $(if ($deliveryDest -in @('J', 'D', 'Q')) { 'Bad' } elseif ($deliveryDest -eq 'I') { 'Good' } else { 'Neutral' })
            $items.Add((Format-ReportItem -Section $sec -Name 'Delivery Destination (dest)' -Result $deliveryDest -Status $destStatus -Description $destDescription -Raw $delivery))
            if ($deliveryDest -in @('J', 'D', 'Q')) { $risk.Add("Delivered to $deliveryDestText") }
            elseif ($deliveryDest -eq 'I') { $positive.Add('Delivered to Inbox') }
        }
        $rf = [regex]::Match($delivery, '(?i)\bRF\s*:\s*([^;]+)')
        if ($rf.Success) {
            $items.Add((Format-ReportItem -Section $sec -Name 'Routing Flag (RF)' -Result $rf.Groups[1].Value.Trim() -Status Info -Description 'Internal message routing information.'))
        }
        $ucf = [regex]::Match($delivery, '(?i)\bucf\s*:\s*(\d)')
        if ($ucf.Success -and $ucf.Groups[1].Value -eq '1') {
            $items.Add((Format-ReportItem -Section $sec -Name 'User Safe Sender (ucf)' -Result '1' -Status Info -Description 'Message matched a sender in the recipient''s Safe Senders list.'))
        }
    }

    # ---------------- Defender for Office 365 ----------------
    $sec = 'Defender for Office 365'
    $sa = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-MS-Exchange-Organization-SafeAttachment-Result'
    $saVerdict = $null
    if ($null -ne $sa) {
        $sam = [regex]::Match($sa, '^\s*([A-Za-z]+)')
        $saVerdict = $(if ($sam.Success) { $sam.Groups[1].Value } else { $sa })
        $saDescription = switch ($saVerdict.ToLowerInvariant()) {
            'clean' { 'No malicious content detected in attachments by Safe Attachments.' }
            'block' { 'Malicious content detected; attachment(s) blocked or removed.' }
            'replace' { 'Malicious attachment replaced with a placeholder.' }
            'dynamicdelivery' { 'Dynamic Delivery: attachments are scanned and delivered when clean.' }
            default { "Safe Attachments result: $sa" }
        }
        $saStatus = $(if ($saVerdict -match '^(?i)clean$') { 'Good' } elseif ($saVerdict -match '^(?i)(block|replace)$') { 'Bad' } else { 'Neutral' })
        $items.Add((Format-ReportItem -Section $sec -Name 'Safe Attachments Result' -Result $sa.ToUpperInvariant() -Status $saStatus -Description $saDescription -Reference 'https://learn.microsoft.com/en-us/defender-office-365/safe-attachments-about' -Raw $sa))
        if ($saStatus -eq 'Bad') { $risk.Add("Safe Attachments $saVerdict") }
    }
    else {
        $items.Add((Format-ReportItem -Section $sec -Name 'Safe Attachments' -Result 'NOT PROCESSED / NO HEADER' -Status Neutral -Description 'Safe Attachments may not be enabled, the message had no attachments, or the header was removed.'))
    }

    $sl = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-MS-Exchange-Organization-SafeLinks-Result'
    if ($null -ne $sl) {
        $items.Add((Format-ReportItem -Section $sec -Name 'Safe Links Result' -Result $sl.ToUpperInvariant() -Status $(if ($sl -match '^(?i)clean') { 'Good' } elseif ($sl -match '^(?i)block') { 'Bad' } else { 'Neutral' }) -Description 'Safe Links processing result.'))
    }

    # ---------------- Transport rules ----------------
    $sec = 'Transport Rules'
    $ruleHeaders = @($headers | Where-Object { $_.Name -match '(?i)^X-MS-Exchange-.*(?:Transport-Rule|Processed-By-MBT|Organization-RulesExecuted|ETR)' })
    if ($ruleHeaders.Count -gt 0) {
        foreach ($rh in $ruleHeaders) {
            $items.Add((Format-ReportItem -Section $sec -Name $rh.Name -Result $(if ($rh.Value) { $rh.Value } else { 'Present' }) -Status Info -Description 'Indicates processing by Exchange transport (mail flow) rules.' -Reference 'https://learn.microsoft.com/en-us/exchange/security-and-compliance/mail-flow-rules/mail-flow-rules'))
        }
    }
    else {
        $items.Add((Format-ReportItem -Section $sec -Name 'Transport Rule Processing' -Result 'NO INDICATION' -Status Neutral -Description 'No standard header indicates transport rule processing (most rules do not stamp a header).'))
    }

    # ---------------- General ----------------
    $sec = 'General'
    $subjectRaw = Get-FirstHeaderFieldValue -Headers $headers -Name 'Subject'
    $subject = ConvertFrom-EncodedWord -Text $subjectRaw
    if ($null -ne $subject) {
        $items.Add((Format-ReportItem -Section $sec -Name 'Subject' -Result $(if ($subject -eq '') { '(empty)' } else { $subject }) -Status Info -Raw $subjectRaw))
        if ($subject -match '(?i)\[SPAM\]|\[BULK\]|\*\*\*SPAM\*\*\*|\[SUSPECTED SPAM\]|\[JUNK\]') {
            $items.Add((Format-ReportItem -Section $sec -Name 'Subject Spam Tag' -Result 'PRESENT' -Status Bad -Description 'Subject line contains a common spam/bulk tag.'))
            $risk.Add('Subject contains spam tag')
        }
    }
    $fromRaw = Get-FirstHeaderFieldValue -Headers $headers -Name 'From'
    $fromDecoded = ConvertFrom-EncodedWord -Text $fromRaw
    if ($null -ne $fromRaw) {
        $items.Add((Format-ReportItem -Section $sec -Name 'From' -Result $fromDecoded -Status Info -Raw $fromRaw))
    }
    $dateRaw = Get-FirstHeaderFieldValue -Headers $headers -Name 'Date'
    if ($null -ne $dateRaw) {
        $items.Add((Format-ReportItem -Section $sec -Name 'Date' -Result $dateRaw -Status Info))
    }
    $origIP = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-Originating-IP'
    if ($null -ne $origIP) {
        $oip = Get-IPAddressFromText -Text $origIP
        $items.Add((Format-ReportItem -Section $sec -Name 'Originating IP (X-Originating-IP)' -Result $(if ($oip) { $oip } else { $origIP }) -Status Info -Description 'Client IP recorded by the submitting server.'))
    }
    $cip = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-MS-Exchange-Organization-ConnectingIP'
    if ($null -ne $cip) {
        $items.Add((Format-ReportItem -Section $sec -Name 'Connecting IP' -Result $cip -Status Info -Description 'IP address that connected to Exchange Online (X-MS-Exchange-Organization-ConnectingIP).'))
    }
    $messageId = Get-FirstHeaderFieldValue -Headers $headers -Name 'Message-ID'
    if ($null -eq $messageId) { $messageId = Get-FirstHeaderFieldValue -Headers $headers -Name 'Message-Id' }
    if ($null -ne $messageId) {
        $items.Add((Format-ReportItem -Section $sec -Name 'Message-ID' -Result $messageId -Status Info -Description 'Unique identifier set by the sending system.'))
    }
    $nmid = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-MS-Exchange-Organization-Network-Message-Id'
    if ($null -ne $nmid) {
        $items.Add((Format-ReportItem -Section $sec -Name 'Network Message ID' -Result $nmid -Status Info -Description 'Exchange Online identifier, useful for message trace and Threat Explorer.'))
    }
    $authAs = Get-FirstHeaderFieldValue -Headers $headers -Name 'X-MS-Exchange-Organization-AuthAs'
    if ($null -ne $authAs) {
        $items.Add((Format-ReportItem -Section $sec -Name 'AuthAs' -Result $authAs -Status Info -Description 'Whether the sender authenticated to the organization (Internal) or not (Anonymous).'))
    }
    $replyTo = Get-FirstHeaderFieldValue -Headers $headers -Name 'Reply-To'
    if ($null -ne $replyTo) {
        $items.Add((Format-ReportItem -Section $sec -Name 'Reply-To' -Result (ConvertFrom-EncodedWord -Text $replyTo) -Status Info))
    }

    $returnPathRaw = Get-FirstHeaderFieldValue -Headers $headers -Name 'Return-Path'
    $returnPathEmail = ''
    $fromEmail = ''
    if ($null -ne $returnPathRaw -and $null -ne $fromRaw) {
        $returnPathEmail = Get-EmailAddressFromHeader -Value $returnPathRaw
        $fromEmail = Get-EmailAddressFromHeader -Value $fromDecoded
        if ($returnPathEmail -eq '') {
            $items.Add((Format-ReportItem -Section $sec -Name 'Return-Path vs From' -Result 'NULL RETURN-PATH' -Status Neutral -Description "Return-Path is empty (<>), typical of bounces or auto-replies. From: $fromEmail"))
        }
        elseif ($fromEmail -eq '') {
            $items.Add((Format-ReportItem -Section $sec -Name 'Return-Path vs From' -Result 'INFO' -Status Neutral -Description "Could not extract an address from From ('$fromDecoded')."))
        }
        elseif ($returnPathEmail -ieq $fromEmail) {
            $items.Add((Format-ReportItem -Section $sec -Name 'Return-Path vs From' -Result 'MATCH' -Status Good -Description "Return-Path and From addresses match: $returnPathEmail"))
        }
        else {
            $rpDomain = Get-EmailDomain -Address $returnPathEmail
            $fromDomain = Get-EmailDomain -Address $fromEmail
            if ($rpDomain -ne '' -and $fromDomain -ne '' -and $rpDomain -ne $fromDomain) {
                $items.Add((Format-ReportItem -Section $sec -Name 'Return-Path vs From' -Result 'MISMATCH (DOMAINS)' -Status Warn -Description "Return-Path domain ($rpDomain) differs from From domain ($fromDomain). Return-Path: $returnPathEmail, From: $fromEmail. Common for bulk senders and forwarding, but also spoofing."))
                $neutral.Add("Return-Path domain ($rpDomain) differs from From domain ($fromDomain)")
            }
            else {
                $items.Add((Format-ReportItem -Section $sec -Name 'Return-Path vs From' -Result 'MISMATCH (ADDRESSES, SAME DOMAIN)' -Status Neutral -Description "Return-Path ($returnPathEmail) differs from From ($fromEmail) but the domains match."))
            }
        }
    }
    if ($null -ne $replyTo -and $fromEmail -eq '' -and $null -ne $fromRaw) { $fromEmail = Get-EmailAddressFromHeader -Value $fromDecoded }
    if ($null -ne $replyTo -and $null -ne $fromRaw) {
        $rtEmail = Get-EmailAddressFromHeader -Value (ConvertFrom-EncodedWord -Text $replyTo)
        $fe = Get-EmailAddressFromHeader -Value $fromDecoded
        if ($rtEmail -and $fe -and (Get-EmailDomain -Address $rtEmail) -ne (Get-EmailDomain -Address $fe)) {
            $items.Add((Format-ReportItem -Section $sec -Name 'Reply-To vs From' -Result 'DIFFERENT DOMAINS' -Status Warn -Description "Reply-To ($rtEmail) uses a different domain from From ($fe). Check where replies would go."))
            $neutral.Add('Reply-To domain differs from From domain')
        }
    }

    # ---------------- Received chain ----------------
    $receivedValues = @(Get-HeaderFieldValue -Headers $headers -Name 'Received')
    $hopChain = Get-ReceivedHopChain -ReceivedValues $receivedValues
    if ($hopChain.Hops.Count -gt 0) {
        $unparsed = @($hopChain.Hops | Where-Object { $null -eq $_.TimestampUtc })
        if ($unparsed.Count -gt 0) {
            $warnings.Add("$($unparsed.Count) Received header(s) had no parseable timestamp.")
        }
    }

    # ---------------- Verdict ----------------
    $verdict = ''
    $verdictText = ''
    $verdictStatus = 'Neutral'
    $malware = @($risk | Where-Object { $_ -match 'Malware|Safe Attachments' })
    if ($malware.Count -gt 0 -or ($risk -contains 'DMARC Fail' -and $risk -contains 'CompAuth Fail') -or @($risk | Where-Object { $_ -match 'Phishing' }).Count -gt 0) {
        $verdict = 'HIGH RISK / SPAM OR MALICIOUS'
        $verdictText = 'This message shows strong indicators of being spam, phishing or malicious.'
        $verdictStatus = 'Bad'
    }
    elseif (($null -ne $sclInt -and $sclInt -ge 5) -or $risk.Count -gt ($positive.Count + $neutral.Count)) {
        $verdict = 'POTENTIAL RISK / LIKELY SPAM'
        $verdictText = 'This message has several characteristics of spam or unwanted mail.'
        $verdictStatus = 'Warn'
    }
    elseif ($positive.Count -gt $risk.Count) {
        $verdict = 'LIKELY LEGITIMATE'
        $verdictText = 'This message appears to be legitimate based on key checks.'
        $verdictStatus = 'Good'
    }
    else {
        $verdict = 'MIXED RESULTS / CAUTION ADVISED'
        $verdictText = 'Review details carefully. Some checks passed, others raised concerns.'
        $verdictStatus = 'Neutral'
    }

    $recommendations = [System.Collections.Generic.List[string]]::new()
    if ($verdictStatus -eq 'Bad' -or ($null -ne $sclInt -and $sclInt -ge 5)) {
        $recommendations.Add('If this message is unexpected, treat it with extreme caution. Do not click links or open attachments.')
        $recommendations.Add('If it is legitimate but misclassified (false positive), the sender should review SPF, DKIM and DMARC records and sending practices.')
        $recommendations.Add('Report confirmed phishing or malware to your security team.')
    }
    elseif ($risk.Count -gt 0) {
        $recommendations.Add('Some risk factors were identified. Verify the sender and content if the message is unexpected.')
        $recommendations.Add('If the sender is known, they may need to correct authentication issues (SPF/DKIM/DMARC).')
    }
    else {
        $recommendations.Add('The message appears largely legitimate based on technical header analysis.')
        $recommendations.Add('Always apply standard precautions, such as being wary of unexpected requests or attachments.')
    }

    return [pscustomobject]@{
        ScriptVersion   = $script:ScriptVersion
        Source          = $Source
        AnalyzedAt      = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
        HeaderCount     = $headers.Count
        HasBody         = $parsed.HasBody
        LineEndings     = $parsed.HeaderLineEnd
        Verdict         = $verdict
        VerdictDetail   = $verdictText
        VerdictStatus   = $verdictStatus
        DeliveryDestination = $deliveryDestText
        SCL             = $sclInt
        BCL             = $bcl
        PCL             = $pcl
        Authentication  = [pscustomobject]$authSummary
        ARC             = $arcChain
        RiskFactors     = $risk.ToArray()
        PositiveFactors = $positive.ToArray()
        NeutralFactors  = $neutral.ToArray()
        Recommendations = $recommendations.ToArray()
        Items           = $items.ToArray()
        Hops            = $hopChain.Hops
        TotalDelaySeconds = $hopChain.TotalDelaySeconds
        MaxDelaySeconds = $hopChain.MaxDelaySeconds
        Warnings        = $warnings.ToArray()
        Headers         = $headers
    }
}
#endregion Helpers

#region Output

function Get-StatusColor {
    param([string]$Status)
    switch ($Status) {
        'Good' { return 'Green' }
        'Bad' { return 'Red' }
        'Warn' { return 'Yellow' }
        'Neutral' { return 'Gray' }
        default { return 'White' }
    }
}

function Write-ConsoleReport {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Coloured console report is the intended user interface.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Analysis,

        [switch]$Details,

        [switch]$RawHeaders
    )

    $bar = '=' * 80
    Write-Host ''
    Write-Host $bar -ForegroundColor Cyan
    Write-Host 'EXCHANGE ONLINE EMAIL HEADER SPAM ANALYSIS REPORT' -ForegroundColor Yellow
    Write-Host $bar -ForegroundColor Cyan
    Write-Host "Source: $($Analysis.Source)" -ForegroundColor Gray
    Write-Host "Header fields: $($Analysis.HeaderCount)   Line endings: $($Analysis.LineEndings)   Script version: $($Analysis.ScriptVersion)" -ForegroundColor Gray

    $sections = @('Authentication', 'Spam Filtering', 'Defender for Office 365', 'Transport Rules', 'General')
    foreach ($section in $sections) {
        $sectionItems = @($Analysis.Items | Where-Object { $_.Section -eq $section })
        if ($sectionItems.Count -eq 0) { continue }
        Write-Host ''
        Write-Host $section.ToUpperInvariant() -ForegroundColor Green
        Write-Host ('-' * $section.Length) -ForegroundColor Green
        foreach ($item in $sectionItems) {
            Write-Host "  [$($item.Name)]" -NoNewline -ForegroundColor Cyan
            Write-Host " $($item.Result)" -ForegroundColor (Get-StatusColor -Status $item.Status)
            if ($item.Description) { Write-Host "    Description: $($item.Description)" -ForegroundColor Gray }
            if ($Details) {
                if ($item.Details) { Write-Host "    Details: $($item.Details)" -ForegroundColor Magenta }
                if ($item.Reference) { Write-Host "    Reference: $($item.Reference)" -ForegroundColor DarkGray }
                if ($RawHeaders -and $item.Raw) { Write-Host "    Raw Header Value: $($item.Raw)" -ForegroundColor DarkGray }
            }
        }
    }

    Write-Host ''
    Write-Host 'RECEIVED HOPS (OLDEST FIRST)' -ForegroundColor Green
    Write-Host ('-' * 28) -ForegroundColor Green
    $hops = @($Analysis.Hops)
    if ($hops.Count -eq 0) {
        Write-Host '  No Received headers found.' -ForegroundColor Gray
    }
    foreach ($hop in $hops) {
        $delayText = ''
        if ($null -ne $hop.DelaySeconds) { $delayText = "  delay: $($hop.DelaySeconds) s" }
        $ipText = $(if ($hop.IP) { " [$($hop.IP)]" } else { '' })
        $timeText = $(if ($hop.TimestampUtc) { $hop.TimestampUtc } else { "unparsed date: $($hop.DateText)" })
        Write-Host ("  {0,2}. from {1}{2} by {3} with {4}" -f $hop.Hop, $hop.From, $ipText, $hop.By, $hop.With) -ForegroundColor White
        $delayColor = 'Gray'
        if ($null -ne $hop.DelaySeconds -and $hop.DelaySeconds -ge 300) { $delayColor = 'Yellow' }
        if ($null -ne $hop.DelaySeconds -and $hop.DelaySeconds -lt 0) { $delayColor = 'Yellow' }
        Write-Host "      $timeText$delayText" -ForegroundColor $delayColor
        if ($hop.Note) { Write-Host "      Note: $($hop.Note)" -ForegroundColor Yellow }
        if ($Details -and $RawHeaders) { Write-Host "      Raw: $($hop.Raw)" -ForegroundColor DarkGray }
    }
    if ($null -ne $Analysis.TotalDelaySeconds) {
        Write-Host "  Total transit time: $($Analysis.TotalDelaySeconds) s" -ForegroundColor Cyan
    }

    Write-Host ''
    Write-Host 'ANALYSIS SUMMARY & RECOMMENDATIONS' -ForegroundColor Green
    Write-Host ('-' * 34) -ForegroundColor Green
    Write-Host '  MESSAGE VERDICT:' -ForegroundColor Yellow
    Write-Host "  $('─' * 50)" -ForegroundColor Yellow
    Write-Host "  $($Analysis.Verdict)" -ForegroundColor (Get-StatusColor -Status $Analysis.VerdictStatus)
    Write-Host "     $($Analysis.VerdictDetail)" -ForegroundColor (Get-StatusColor -Status $Analysis.VerdictStatus)
    Write-Host ''
    Write-Host "  Final destination (from delivery header): $($Analysis.DeliveryDestination)" -ForegroundColor Cyan
    Write-Host ''
    Write-Host '  RISK FACTORS IDENTIFIED:' -ForegroundColor Red
    if (@($Analysis.RiskFactors).Count -eq 0) { Write-Host '    None significant.' -ForegroundColor Green }
    foreach ($f in @($Analysis.RiskFactors)) { Write-Host "    - $f" -ForegroundColor Red }
    Write-Host ''
    Write-Host '  POSITIVE / NEUTRAL INDICATORS:' -ForegroundColor Green
    foreach ($f in @($Analysis.PositiveFactors)) { Write-Host "    + $f" -ForegroundColor Green }
    foreach ($f in @($Analysis.NeutralFactors)) { Write-Host "    o $f" -ForegroundColor Gray }
    Write-Host ''
    Write-Host '  RECOMMENDATIONS:' -ForegroundColor Yellow
    foreach ($f in @($Analysis.Recommendations)) { Write-Host "    * $f" -ForegroundColor Gray }

    if (@($Analysis.Warnings).Count -gt 0) {
        Write-Host ''
        Write-Host 'PARSING WARNINGS' -ForegroundColor Yellow
        foreach ($w in @($Analysis.Warnings)) { Write-Host "  - $w" -ForegroundColor Yellow }
    }
    Write-Host ''
}

function ConvertTo-TextReport {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Analysis,

        [switch]$Details,

        [switch]$RawHeaders
    )
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine('EXCHANGE ONLINE EMAIL HEADER SPAM ANALYSIS REPORT')
    [void]$sb.AppendLine(('=' * 80))
    [void]$sb.AppendLine("Source: $($Analysis.Source)")
    [void]$sb.AppendLine("Header fields: $($Analysis.HeaderCount)   Line endings: $($Analysis.LineEndings)   Script version: $($Analysis.ScriptVersion)")
    foreach ($section in @('Authentication', 'Spam Filtering', 'Defender for Office 365', 'Transport Rules', 'General')) {
        $sectionItems = @($Analysis.Items | Where-Object { $_.Section -eq $section })
        if ($sectionItems.Count -eq 0) { continue }
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine($section.ToUpperInvariant())
        [void]$sb.AppendLine(('-' * $section.Length))
        foreach ($item in $sectionItems) {
            [void]$sb.AppendLine("  [$($item.Name)] $($item.Result)")
            if ($item.Description) { [void]$sb.AppendLine("    Description: $($item.Description)") }
            if ($Details) {
                if ($item.Details) { [void]$sb.AppendLine("    Details: $($item.Details)") }
                if ($item.Reference) { [void]$sb.AppendLine("    Reference: $($item.Reference)") }
                if ($RawHeaders -and $item.Raw) { [void]$sb.AppendLine("    Raw Header Value: $($item.Raw)") }
            }
        }
    }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('RECEIVED HOPS (OLDEST FIRST)')
    $hops = @($Analysis.Hops)
    if ($hops.Count -eq 0) { [void]$sb.AppendLine('  No Received headers found.') }
    foreach ($hop in $hops) {
        $delayText = $(if ($null -ne $hop.DelaySeconds) { "  delay: $($hop.DelaySeconds) s" } else { '' })
        $ipText = $(if ($hop.IP) { " [$($hop.IP)]" } else { '' })
        $timeText = $(if ($hop.TimestampUtc) { $hop.TimestampUtc } else { "unparsed date: $($hop.DateText)" })
        [void]$sb.AppendLine(("  {0,2}. from {1}{2} by {3} with {4}" -f $hop.Hop, $hop.From, $ipText, $hop.By, $hop.With))
        [void]$sb.AppendLine("      $timeText$delayText")
        if ($hop.Note) { [void]$sb.AppendLine("      Note: $($hop.Note)") }
    }
    if ($null -ne $Analysis.TotalDelaySeconds) { [void]$sb.AppendLine("  Total transit time: $($Analysis.TotalDelaySeconds) s") }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('ANALYSIS SUMMARY & RECOMMENDATIONS')
    [void]$sb.AppendLine("  MESSAGE VERDICT: $($Analysis.Verdict)")
    [void]$sb.AppendLine("     $($Analysis.VerdictDetail)")
    [void]$sb.AppendLine("  Final destination (from delivery header): $($Analysis.DeliveryDestination)")
    [void]$sb.AppendLine('  RISK FACTORS IDENTIFIED:')
    if (@($Analysis.RiskFactors).Count -eq 0) { [void]$sb.AppendLine('    None significant.') }
    foreach ($f in @($Analysis.RiskFactors)) { [void]$sb.AppendLine("    - $f") }
    [void]$sb.AppendLine('  POSITIVE / NEUTRAL INDICATORS:')
    foreach ($f in @($Analysis.PositiveFactors)) { [void]$sb.AppendLine("    + $f") }
    foreach ($f in @($Analysis.NeutralFactors)) { [void]$sb.AppendLine("    o $f") }
    [void]$sb.AppendLine('  RECOMMENDATIONS:')
    foreach ($f in @($Analysis.Recommendations)) { [void]$sb.AppendLine("    * $f") }
    if (@($Analysis.Warnings).Count -gt 0) {
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('PARSING WARNINGS')
        foreach ($w in @($Analysis.Warnings)) { [void]$sb.AppendLine("  - $w") }
    }
    return $sb.ToString()
}

function ConvertTo-HtmlReport {
    # Builds a self-contained HTML report. Every value that originates from the message headers is HTML-encoded.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Analysis,

        [switch]$Details,

        [switch]$RawHeaders
    )
    $css = @'
body { font-family: Segoe UI, Arial, sans-serif; margin: 24px; color: #222; background: #fafafa; }
h1 { font-size: 22px; } h2 { font-size: 17px; margin-top: 28px; border-bottom: 2px solid #0078d4; padding-bottom: 4px; }
table { border-collapse: collapse; width: 100%; background: #fff; }
th, td { border: 1px solid #ddd; padding: 6px 8px; text-align: left; vertical-align: top; font-size: 13px; word-break: break-word; }
th { background: #f0f4f8; }
.Good { color: #107c10; font-weight: 600; } .Bad { color: #c50f1f; font-weight: 600; }
.Warn { color: #b36b00; font-weight: 600; } .Neutral { color: #666; } .Info { color: #222; }
.verdict { padding: 12px 16px; background: #fff; border-left: 6px solid #888; margin: 12px 0; }
.meta { color: #555; font-size: 13px; }
.raw { font-family: Consolas, monospace; font-size: 12px; color: #555; }
ul { margin-top: 4px; }
'@
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine('<!DOCTYPE html>')
    [void]$sb.AppendLine('<html lang="en"><head><meta charset="utf-8">')
    [void]$sb.AppendLine('<meta name="viewport" content="width=device-width, initial-scale=1">')
    [void]$sb.AppendLine('<title>Email Header Report</title>')
    [void]$sb.AppendLine("<style>`n$css`n</style></head><body>")
    [void]$sb.AppendLine('<h1>Exchange Online Email Header Spam Analysis Report</h1>')
    [void]$sb.AppendLine("<p class=`"meta`">Source: $(ConvertTo-HtmlSafeText -Text $Analysis.Source)<br>Analyzed: $(ConvertTo-HtmlSafeText -Text $Analysis.AnalyzedAt)<br>Header fields: $($Analysis.HeaderCount) &middot; Line endings: $(ConvertTo-HtmlSafeText -Text $Analysis.LineEndings) &middot; Script version: $(ConvertTo-HtmlSafeText -Text $Analysis.ScriptVersion)</p>")

    $vs = ConvertTo-HtmlSafeText -Text $Analysis.VerdictStatus
    [void]$sb.AppendLine("<div class=`"verdict`"><div class=`"$vs`">$(ConvertTo-HtmlSafeText -Text $Analysis.Verdict)</div><div>$(ConvertTo-HtmlSafeText -Text $Analysis.VerdictDetail)</div><div class=`"meta`">Final destination: $(ConvertTo-HtmlSafeText -Text $Analysis.DeliveryDestination)</div></div>")

    foreach ($section in @('Authentication', 'Spam Filtering', 'Defender for Office 365', 'Transport Rules', 'General')) {
        $sectionItems = @($Analysis.Items | Where-Object { $_.Section -eq $section })
        if ($sectionItems.Count -eq 0) { continue }
        [void]$sb.AppendLine("<h2>$(ConvertTo-HtmlSafeText -Text $section)</h2>")
        $extra = $(if ($Details) { '<th>Details</th>' } else { '' })
        [void]$sb.AppendLine("<table><thead><tr><th>Check</th><th>Result</th><th>Description</th>$extra</tr></thead><tbody>")
        foreach ($item in $sectionItems) {
            $st = ConvertTo-HtmlSafeText -Text $item.Status
            $detailCell = ''
            if ($Details) {
                $d = ConvertTo-HtmlSafeText -Text $item.Details
                if ($item.Reference) { $d += "<br><span class=`"meta`">$(ConvertTo-HtmlSafeText -Text $item.Reference)</span>" }
                if ($RawHeaders -and $item.Raw) { $d += "<br><span class=`"raw`">$(ConvertTo-HtmlSafeText -Text $item.Raw)</span>" }
                $detailCell = "<td>$d</td>"
            }
            [void]$sb.AppendLine("<tr><td>$(ConvertTo-HtmlSafeText -Text $item.Name)</td><td class=`"$st`">$(ConvertTo-HtmlSafeText -Text $item.Result)</td><td>$(ConvertTo-HtmlSafeText -Text $item.Description)</td>$detailCell</tr>")
        }
        [void]$sb.AppendLine('</tbody></table>')
    }

    [void]$sb.AppendLine('<h2>Received hops (oldest first)</h2>')
    $hops = @($Analysis.Hops)
    if ($hops.Count -eq 0) {
        [void]$sb.AppendLine('<p>No Received headers found.</p>')
    }
    else {
        [void]$sb.AppendLine('<table><thead><tr><th>Hop</th><th>From</th><th>IP</th><th>By</th><th>With</th><th>Timestamp</th><th>Delay (s)</th><th>Note</th></tr></thead><tbody>')
        foreach ($hop in $hops) {
            $timeText = $(if ($hop.TimestampUtc) { $hop.TimestampUtc } else { $hop.DateText })
            [void]$sb.AppendLine("<tr><td>$($hop.Hop)</td><td>$(ConvertTo-HtmlSafeText -Text $hop.From)</td><td>$(ConvertTo-HtmlSafeText -Text $hop.IP)</td><td>$(ConvertTo-HtmlSafeText -Text $hop.By)</td><td>$(ConvertTo-HtmlSafeText -Text $hop.With)</td><td>$(ConvertTo-HtmlSafeText -Text $timeText)</td><td>$(ConvertTo-HtmlSafeText -Text ([string]$hop.DelaySeconds))</td><td>$(ConvertTo-HtmlSafeText -Text $hop.Note)</td></tr>")
        }
        [void]$sb.AppendLine('</tbody></table>')
        if ($null -ne $Analysis.TotalDelaySeconds) {
            [void]$sb.AppendLine("<p>Total transit time: $(ConvertTo-HtmlSafeText -Text ([string]$Analysis.TotalDelaySeconds)) s</p>")
        }
    }

    [void]$sb.AppendLine('<h2>Summary</h2>')
    foreach ($group in @(@('Risk factors', @($Analysis.RiskFactors), 'None significant.'), @('Positive indicators', @($Analysis.PositiveFactors), 'None.'), @('Neutral indicators', @($Analysis.NeutralFactors), 'None.'), @('Recommendations', @($Analysis.Recommendations), ''))) {
        [void]$sb.AppendLine("<h3>$(ConvertTo-HtmlSafeText -Text $group[0])</h3><ul>")
        if (@($group[1]).Count -eq 0 -and $group[2]) { [void]$sb.AppendLine("<li>$(ConvertTo-HtmlSafeText -Text $group[2])</li>") }
        foreach ($f in @($group[1])) { [void]$sb.AppendLine("<li>$(ConvertTo-HtmlSafeText -Text $f)</li>") }
        [void]$sb.AppendLine('</ul>')
    }

    if (@($Analysis.Warnings).Count -gt 0) {
        [void]$sb.AppendLine('<h2>Parsing warnings</h2><ul>')
        foreach ($w in @($Analysis.Warnings)) { [void]$sb.AppendLine("<li>$(ConvertTo-HtmlSafeText -Text $w)</li>") }
        [void]$sb.AppendLine('</ul>')
    }
    [void]$sb.AppendLine('<p class="meta">Generated by email-header-report.ps1 (CIAOPS). Header content is supplied by the sender and is shown encoded.</p>')
    [void]$sb.AppendLine('</body></html>')
    return $sb.ToString()
}

function Resolve-ReportOutputPath {
    param(
        [AllowNull()][AllowEmptyString()][string]$Path,
        [Parameter(Mandatory = $true)][string]$DefaultName
    )
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return (Join-Path -Path (Get-Location -PSProvider FileSystem).ProviderPath -ChildPath $DefaultName)
    }
    $wantsFolder = $Path.EndsWith('/') -or $Path.EndsWith('\')
    $full = Resolve-UserPath -Path $Path
    if ($wantsFolder -and -not (Test-Path -LiteralPath $full -PathType Container)) {
        [void](New-Item -Path $full -ItemType Directory -Force)
    }
    if (Test-Path -LiteralPath $full -PathType Container) {
        $full = Join-Path -Path $full -ChildPath $DefaultName
    }
    $parent = Split-Path -Path $full -Parent
    if ($parent -and -not (Test-Path -LiteralPath $parent -PathType Container)) {
        [void](New-Item -Path $parent -ItemType Directory -Force)
    }
    return $full
}

function Write-Utf8File {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Content
    )
    [System.IO.File]::WriteAllText($Path, $Content, [System.Text.UTF8Encoding]::new($false))
}

function Open-ReportInBrowser {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Coloured console report is the intended user interface.')]
    param(
        [Parameter(Mandatory = $true)][string]$Path
    )
    try {
        if (Test-IsWindowsPlatform) {
            Start-Process -FilePath $Path | Out-Null
        }
        elseif (Test-IsMacOSPlatform) {
            & open $Path
        }
        elseif (Get-Command -Name xdg-open -ErrorAction SilentlyContinue) {
            & xdg-open $Path 2>$null
        }
        else {
            Write-Host "No browser launcher found. Open the report manually: $Path" -ForegroundColor Yellow
            return
        }
        Write-Host "Opened HTML report in the default browser: $Path" -ForegroundColor Green
    }
    catch {
        Write-Warning "Could not open the browser: $($_.Exception.Message). Open the report manually: $Path"
    }
}
#endregion Output

#region Main

function Read-HeaderInputFile {
    param(
        [Parameter(Mandatory = $true)][string]$Path
    )
    $full = Resolve-UserPath -Path $Path
    if (-not (Test-Path -LiteralPath $full)) {
        throw "File not found: $full"
    }
    if (Test-Path -LiteralPath $full -PathType Container) {
        throw "Path is a folder, not a header file: $full"
    }
    $bytes = [System.IO.File]::ReadAllBytes($full)
    if ($bytes.Length -ge 2 -and (($bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) -or ($bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF))) {
        $text = [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
        if ($bytes[0] -eq 0xFE) { $text = [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2) }
    }
    else {
        # UTF-8 (with or without BOM); invalid sequences fall back to Latin-1 so legacy 8-bit headers stay readable.
        try {
            $text = [System.Text.UTF8Encoding]::new($false, $true).GetString($bytes)
        }
        catch [System.Text.DecoderFallbackException] {
            $text = [System.Text.Encoding]::GetEncoding(28591).GetString($bytes)
        }
    }
    if ($text.Length -gt 0 -and $text[0] -eq [char]0xFEFF) { $text = $text.Substring(1) }
    return [pscustomobject]@{ Path = $full; Text = $text; Bytes = $bytes.Length }
}

function Invoke-EmailHeaderReport {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Coloured console report is the intended user interface.')]
    [CmdletBinding()]
    param(
        [string]$FilePath,
        [AllowNull()][AllowEmptyString()][string]$Text,
        [switch]$FromPipeline,
        [string]$Format = 'Console',
        [string]$OutPath,
        [switch]$Details,
        [switch]$RawHeaders,
        [switch]$SkipBrowser,
        [switch]$ReturnObject
    )

    $content = $null
    $source = ''
    try {
        if ($FromPipeline) {
            $content = $Text
            $source = '(pipeline input)'
            if ([string]::IsNullOrWhiteSpace($content)) {
                Write-Error 'The pipeline input did not contain any header text.'
                $script:ReportExitCode = 1; return
            }
        }
        elseif ([string]::IsNullOrWhiteSpace($FilePath)) {
            Write-Error 'Specify -HeaderFilePath <file>, or pipe header text to the script. See Get-Help .\email-header-report.ps1 -Full.'
            $script:ReportExitCode = 1; return
        }
        else {
            $headerInput = Read-HeaderInputFile -Path $FilePath
            $content = $headerInput.Text
            $source = $headerInput.Path
        }
    }
    catch {
        Write-Error "Failed to read header input: $($_.Exception.Message)"
        $script:ReportExitCode = 1; return
    }

    if ($Format -eq 'Text' -and [string]::IsNullOrWhiteSpace($OutPath)) {
        Write-Error '-OutputFormat Text requires -OutputPath.'
        $script:ReportExitCode = 1; return
    }

    try {
        $analysis = Get-EmailHeaderAnalysis -Content $content -Source $source
        $outputFiles = [System.Collections.Generic.List[string]]::new()

        switch ($Format) {
            'Console' {
                Write-ConsoleReport -Analysis $analysis -Details:$Details -RawHeaders:$RawHeaders
                if (-not [string]::IsNullOrWhiteSpace($OutPath)) {
                    $target = Resolve-ReportOutputPath -Path $OutPath -DefaultName 'email-header-report.txt'
                    Write-Utf8File -Path $target -Content (ConvertTo-TextReport -Analysis $analysis -Details:$Details -RawHeaders:$RawHeaders)
                    $outputFiles.Add($target)
                    Write-Host "Text report saved: $target" -ForegroundColor Green
                }
            }
            'Text' {
                $target = Resolve-ReportOutputPath -Path $OutPath -DefaultName 'email-header-report.txt'
                Write-Utf8File -Path $target -Content (ConvertTo-TextReport -Analysis $analysis -Details:$Details -RawHeaders:$RawHeaders)
                $outputFiles.Add($target)
                Write-Host "Text report saved: $target" -ForegroundColor Green
            }
            'HTML' {
                $target = Resolve-ReportOutputPath -Path $OutPath -DefaultName 'email-header-report.html'
                Write-Utf8File -Path $target -Content (ConvertTo-HtmlReport -Analysis $analysis -Details:$Details -RawHeaders:$RawHeaders)
                $outputFiles.Add($target)
                Write-ConsoleReport -Analysis $analysis -Details:$Details -RawHeaders:$RawHeaders
                Write-Host "HTML report saved: $target" -ForegroundColor Green
                if (-not $SkipBrowser) { Open-ReportInBrowser -Path $target }
            }
            'JSON' {
                $json = $analysis | Select-Object -Property * -ExcludeProperty Headers | ConvertTo-Json -Depth 8
                if (-not [string]::IsNullOrWhiteSpace($OutPath)) {
                    $target = Resolve-ReportOutputPath -Path $OutPath -DefaultName 'email-header-report.json'
                    Write-Utf8File -Path $target -Content $json
                    $outputFiles.Add($target)
                    Write-Host "JSON report saved: $target" -ForegroundColor Green
                }
                else {
                    Write-Output $json
                }
            }
        }

        if ($ReturnObject) {
            $analysis | Add-Member -NotePropertyName OutputFiles -NotePropertyValue $outputFiles.ToArray() -Force
            Write-Output $analysis
        }
        $script:ReportExitCode = 0; return
    }
    catch {
        Write-Error "An error occurred during analysis: $($_.Exception.Message)"
        Write-Verbose "Stack trace: $($_.ScriptStackTrace)"
        $script:ReportExitCode = 1; return
    }
}

if ($MyInvocation.InvocationName -ne '.') {
    $detailsEnabled = [bool]$ShowDetails -or [bool]$ShowRawHeaders -or ($VerbosePreference -ne 'SilentlyContinue')
    $fromPipeline = ($PSCmdlet.ParameterSetName -eq 'Text')
    $pipelineText = ($script:PipelineChunks -join [Environment]::NewLine)
    if (-not $fromPipeline -and [string]::IsNullOrWhiteSpace($HeaderFilePath) -and [Console]::IsInputRedirected) {
        # Started with -File or as a native command with redirected standard input.
        $stdinText = [Console]::In.ReadToEnd()
        if (-not [string]::IsNullOrWhiteSpace($stdinText)) {
            $fromPipeline = $true
            $pipelineText = $stdinText
        }
    }
    $script:ReportExitCode = 0
    Invoke-EmailHeaderReport -FilePath $HeaderFilePath -Text $pipelineText -FromPipeline:$fromPipeline -Format $OutputFormat -OutPath $OutputPath -Details:$detailsEnabled -RawHeaders:$ShowRawHeaders -SkipBrowser:$NoBrowser -ReturnObject:$PassThru
    exit $script:ReportExitCode
}

#endregion Main

} # end
