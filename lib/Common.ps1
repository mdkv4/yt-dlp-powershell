# Shared helpers dot-sourced by download-youtube.ps1 and download-mp3.ps1:
# configuration loading and filename cleanup, so both scripts read the same
# config.json and name files the same way.

#region Configuration Loading

function Get-Configuration {
    [CmdletBinding()]
    param(
        # Path to config.json (normally next to the calling script).
        [Parameter(Mandatory=$true)]
        [string]$ConfigPath
    )

    Write-Verbose "Loading configuration from config.json"
    $configPath = $ConfigPath
    Write-Verbose "Config path: $configPath"

    # Default configuration
    $defaultConfig = @{
        browser = "firefox"
        profile = ""
        container = ""
        outputDirectory = ""
        defaultFormat = "bv[vcodec*=vp9][height>=1080]+ba/bv[height>=1080]+ba/bv*+ba/b"
        outputFormat = "mkv"
        subtitleLanguages = "en.*"
        embedSubtitles = $true
        embedMetadata = $true
        embedChapters = $true
        cleanFilenames = $true
        addReleaseYear = $true
        correctTitleCase = $true
        lowercaseWords = @(
            'a', 'an', 'as', 'at', 'but', 'by', 'for', 'from', 'in', 'into',
            'nor', 'of', 'on', 'or', 'so', 'the', 'to', 'up', 'with', 'yet',
            'vs', 'vs.', 'v', 'v.', 'ft.', 'ft'
        )
        phrasesToRemove = @(
            '\[Official Music Video\]',
            '\[Official Video\]',
            '\[Official Audio\]',
            '\[Official Lyric Video\]',
            '\[Official Lyrics Video\]',
            '\[Official Visualizer\]',
            '\[Music Video\]',
            '\[Lyric Video\]',
            '\[Lyrics Video\]',
            '\[Audio\]',
            '\[Video\]',
            '\(Official Music Video\)',
            '\(Official Video\)',
            '\(Official Audio\)',
            '\(Official Lyric Video\)',
            '\(Official Lyrics Video\)',
            '\(Official Visualizer\)',
            '\(Music Video\)',
            '\(Lyric Video\)',
            '\(Lyrics Video\)',
            '\(Audio\)',
            '\(Video\)',
            'Official Music Video',
            'Official Video',
            'Official Audio',
            'Official Lyric Video',
            'Official Lyrics Video',
            'Official Visualizer',
            'Music Video',
            'Lyric Video',
            'Lyrics Video',
            '- Topic'
        )
    }

    # Create default config if it doesn't exist
    if (-not (Test-Path $configPath)) {
        Write-Verbose "Config file not found, creating default configuration"
        $defaultConfig | ConvertTo-Json | Set-Content -Path $configPath -Encoding UTF8
        Write-Host "Created default configuration file: $configPath" -ForegroundColor Yellow
        Write-Verbose "Default configuration created successfully"
        return $defaultConfig
    }

    # Load existing config
    Write-Verbose "Reading existing config file"
    try {
        $configJson = Get-Content -Path $configPath -Raw -ErrorAction Stop
        $config = $configJson | ConvertFrom-Json
        Write-Verbose "Config file parsed successfully"

        # Convert to hashtable and ensure all required keys exist
        Write-Verbose "Converting config to hashtable and applying defaults"
        $configHash = @{
            browser = if ($config.browser) { $config.browser } else { $defaultConfig.browser }
            profile = if ($config.PSObject.Properties['profile']) { $config.profile } else { $defaultConfig.profile }
            container = if ($config.PSObject.Properties['container']) { $config.container } else { $defaultConfig.container }
            outputDirectory = if ($config.PSObject.Properties['outputDirectory']) { $config.outputDirectory } else { $defaultConfig.outputDirectory }
            defaultFormat = if ($config.PSObject.Properties['defaultFormat']) { $config.defaultFormat } else { $defaultConfig.defaultFormat }
            outputFormat = if ($config.PSObject.Properties['outputFormat']) { $config.outputFormat } else { $defaultConfig.outputFormat }
            subtitleLanguages = if ($config.PSObject.Properties['subtitleLanguages']) { $config.subtitleLanguages } else { $defaultConfig.subtitleLanguages }
            embedSubtitles = if ($config.PSObject.Properties['embedSubtitles']) { $config.embedSubtitles } else { $defaultConfig.embedSubtitles }
            embedMetadata = if ($config.PSObject.Properties['embedMetadata']) { $config.embedMetadata } else { $defaultConfig.embedMetadata }
            embedChapters = if ($config.PSObject.Properties['embedChapters']) { $config.embedChapters } else { $defaultConfig.embedChapters }
            cleanFilenames = if ($config.PSObject.Properties['cleanFilenames']) { $config.cleanFilenames } else { $defaultConfig.cleanFilenames }
            addReleaseYear = if ($config.PSObject.Properties['addReleaseYear']) { $config.addReleaseYear } else { $defaultConfig.addReleaseYear }
            correctTitleCase = if ($config.PSObject.Properties['correctTitleCase']) { $config.correctTitleCase } else { $defaultConfig.correctTitleCase }
            lowercaseWords = if ($config.PSObject.Properties['lowercaseWords']) { $config.lowercaseWords } else { $defaultConfig.lowercaseWords }
            phrasesToRemove = if ($config.PSObject.Properties['phrasesToRemove']) { $config.phrasesToRemove } else { $defaultConfig.phrasesToRemove }
        }

        Write-Verbose "Configuration loaded successfully: browser=$($configHash.browser), outputDir=$($configHash.outputDirectory)"
        return $configHash
    } catch {
        Write-Verbose "Error loading config: $($_.Exception.Message)"
        Write-Host "Warning: Failed to load config.json. Using defaults." -ForegroundColor Yellow
        Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
        return $defaultConfig
    }
}

#endregion

#region Filename Cleanup

<#
.SYNOPSIS
    Applies title case formatting to a string, preserving certain lowercase words.

.DESCRIPTION
    Capitalizes the first letter of each word except for articles, prepositions,
    and conjunctions (unless they are the first word). Preserves content within
    parentheses and after certain punctuation.

.PARAMETER Text
    The text to convert to title case.

.PARAMETER LowercaseWords
    Array of words that should remain lowercase (unless they are the first word).

.OUTPUTS
    System.String
    The text converted to title case.

.EXAMPLE
    ConvertTo-TitleCase -Text "the power of love" -LowercaseWords @('of', 'the')
    Returns: "The Power of Love"
#>
function ConvertTo-TitleCase {
    [CmdletBinding()]
    param(
        [string]$Text,
        [string[]]$LowercaseWords
    )

    Write-Verbose "Converting to title case: $Text"

    # Split by spaces while preserving the structure
    $words = $Text -split '(\s+)'
    $result = @()
    $isFirstWord = $true

    foreach ($word in $words) {
        # Preserve whitespace as-is
        if ($word -match '^\s+$') {
            $result += $word
            continue
        }

        # Skip empty strings
        if ([string]::IsNullOrEmpty($word)) {
            continue
        }

        # Extract the word without trailing punctuation
        if ($word -match '^(.+?)([.,;:!?\)\]]*)$') {
            $wordPart = $matches[1]
            $punctuation = $matches[2]
        } else {
            $wordPart = $word
            $punctuation = ''
        }

        # Check if word starts with opening punctuation
        if ($wordPart -match '^([\(\[]+)(.+)$') {
            $openingPunct = $matches[1]
            $wordCore = $matches[2]
        } else {
            $openingPunct = ''
            $wordCore = $wordPart
        }

        # Determine if this word should be lowercase
        $shouldBeLowercase = $false
        if (-not $isFirstWord) {
            foreach ($lowerWord in $LowercaseWords) {
                if ($wordCore -ieq $lowerWord) {
                    $shouldBeLowercase = $true
                    break
                }
            }
        }

        # Apply capitalization
        if ($shouldBeLowercase) {
            $convertedWord = $wordCore.ToLower()
        } else {
            # Check if word has mixed case (e.g., McFadden, iPhone, McDonald's)
            # If it does, preserve the internal capitalization
            $hasInternalCaps = $wordCore -cmatch '[a-z][A-Z]'

            if ($hasInternalCaps) {
                # Preserve existing capitalization, just ensure first letter is uppercase
                $convertedWord = $wordCore.Substring(0, 1).ToUpper() + $wordCore.Substring(1)
            } else {
                # Standard title case: capitalize first letter, lowercase the rest
                $convertedWord = $wordCore.Substring(0, 1).ToUpper() + $wordCore.Substring(1).ToLower()
            }
        }

        # Reassemble with punctuation
        $result += "$openingPunct$convertedWord$punctuation"

        # Track if we've seen the first actual word
        if ($wordCore -match '\w') {
            $isFirstWord = $false
        }
    }

    $finalResult = $result -join ''
    Write-Verbose "Title case result: $finalResult"
    return $finalResult
}

<#
.SYNOPSIS
    Generates a cleaned filename by removing unwanted patterns.

.DESCRIPTION
    Pure function that transforms a YouTube video filename by:
    - Removing YouTube video IDs (e.g., [w7Ioi9eheBU])
    - Removing common phrases (Official Video, Music Video, etc.)
    - Cleaning up extra spaces, dashes, and empty brackets
    - Applying title case correction
    - Adding release year in parentheses before the extension
    Does not perform any file operations - only string manipulation.

.PARAMETER OriginalName
    The original filename to clean.

.PARAMETER ReleaseYear
    Optional release year to append before the file extension (e.g., "2024").

.PARAMETER PhrasesToRemove
    Array of regex patterns to remove from the filename (e.g., '\[Official Video\]', 'Music Video').

.PARAMETER CorrectTitleCase
    Whether to apply title case correction to the filename.

.PARAMETER LowercaseWords
    Array of words that should remain lowercase in titles (except at the beginning).

.OUTPUTS
    System.String
    The cleaned filename with YouTube ID and phrases removed, and year added.

.EXAMPLE
    Get-CleanedFilename -OriginalName "Artist - Song [Official Video] [abc12345678].mkv" -ReleaseYear "2024" -PhrasesToRemove @('\[Official Video\]')
    Returns: "Artist - Song (2024).mkv"

.EXAMPLE
    Get-CleanedFilename -OriginalName "Video Title - Topic [w7Ioi9eheBU].mkv" -ReleaseYear $null -PhrasesToRemove @('- Topic')
    Returns: "Video Title.mkv"
#>
function Get-CleanedFilename {
    [CmdletBinding()]
    param(
        [string]$OriginalName,
        [string]$ReleaseYear,
        [string[]]$PhrasesToRemove,
        [bool]$CorrectTitleCase = $false,
        [string[]]$LowercaseWords = @()
    )

    Write-Verbose "Cleaning filename: $OriginalName"
    $newName = $OriginalName

    # Remove YouTube video ID from filename (e.g., [w7Ioi9eheBU])
    $newName = $newName -replace '\[[a-zA-Z0-9_-]{11}\]', ''

    # Remove each phrase from the provided list
    foreach ($phrase in $PhrasesToRemove) {
        $newName = $newName -replace $phrase, ''
    }

    # Replace "featuring" with "ft." (case insensitive, whole word)
    $newName = $newName -ireplace '\bfeaturing\b', 'ft.'
    $newName = $newName -ireplace '\bfeat\.\b', 'ft.'
    $newName = $newName -ireplace '\bfeat\b', 'ft.'

    # Replace "and" with "&" (case insensitive, whole word)
    $newName = $newName -ireplace '\band\b', '&'

    # Sanitize invalid Windows filename characters (must be done before other cleanup)
    # Replace with safe alternatives rather than removing to preserve readability
    $newName = $newName -replace '[<>:"/\\|?*]', '-'  # Invalid Windows chars -> dash
    $newName = $newName -replace '[\x00-\x1F]', ''    # Control characters -> remove

    # Replace problematic Unicode characters that might cause issues.
    # NOTE: These run after the invalid-char sanitization above, so every
    # replacement target MUST itself be a valid Windows filename character.
    # In particular, curly/full-width double quotes must NOT map to " (U+0022),
    # which is invalid in Windows filenames and caused rename failures.
    $newName = $newName -replace '｜', '-'            # Full-width vertical bar -> dash (yt-dlp's substitute for |)
    $newName = $newName -replace '：', '-'            # Full-width colon -> dash (yt-dlp's substitute for :)
    $newName = $newName -replace '[—–]', '-'    # Em/en dash -> regular dash
    $newName = $newName -replace '[‘’‚‛′ʻ]', "'"   # Smart single quotes -> straight single quote
    $newName = $newName -replace '[“”„‟″＂]', "'"   # Smart/full-width double quotes -> single quote (" is invalid in filenames)
    $newName = $newName -replace '…', '...'          # Ellipsis -> three dots

    # Clean up extra spaces and dashes
    $newName = $newName -replace '\s+', ' '  # Multiple spaces to single
    $newName = $newName -replace '\s*-\s*-\s*', ' - '  # Clean up double dashes
    $newName = $newName -replace '\s*-\s*\.', '.'  # Remove dash before extension
    $newName = $newName -replace '^\s*-\s*', ''  # Remove leading dash
    $newName = $newName -replace '\s*-\s*$', ''  # Remove trailing dash (before ext)
    $newName = $newName -replace '\[\s*\]', ''  # Empty brackets
    $newName = $newName -replace '\(\s*\)', ''  # Empty parentheses
    $newName = $newName.Trim()

    # Apply title case correction if enabled
    if ($CorrectTitleCase -and $LowercaseWords.Count -gt 0) {
        Write-Verbose "Applying title case correction"
        # Split filename and extension
        $nameWithoutExt = [System.IO.Path]::GetFileNameWithoutExtension($newName)
        $extension = [System.IO.Path]::GetExtension($newName)

        # Apply title case to the name part only
        $nameWithoutExt = ConvertTo-TitleCase -Text $nameWithoutExt -LowercaseWords $LowercaseWords

        # Reassemble
        $newName = "$nameWithoutExt$extension"
    }

    # Add release year before extension if available
    if ($ReleaseYear) {
        Write-Verbose "Adding release year: $ReleaseYear"
        # Check if any year (4 digits) already exists in filename
        if ($newName -notmatch '\b(19|20)\d{2}\b') {
            # Split filename and extension
            $nameWithoutExt = [System.IO.Path]::GetFileNameWithoutExtension($newName)
            $extension = [System.IO.Path]::GetExtension($newName)

            # Add year in parentheses before extension
            $newName = "$nameWithoutExt ($ReleaseYear)$extension"
        } else {
            Write-Verbose "Year already exists in filename, skipping year addition"
        }
    }

    # Final cleanup: remove any remaining double spaces and trim
    $newName = $newName -replace '\s+', ' '
    $newName = $newName -replace '\s+(\.\w+)$', '$1'  # Remove space before extension
    $newName = $newName.Trim()

    Write-Verbose "Cleaned filename: $newName"
    return $newName
}

#endregion
