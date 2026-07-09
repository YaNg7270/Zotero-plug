param(
  [Parameter(Mandatory = $true)]
  [ValidateSet("status", "snapshot", "scan", "navigate")]
  [string]$Action
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

function Write-Json($value) {
  [Console]::Write(($value | ConvertTo-Json -Depth 100 -Compress))
}

function Get-WordApplication {
  try {
    return [Runtime.InteropServices.Marshal]::GetActiveObject("Word.Application")
  } catch {
    return $null
  }
}

function Get-StyleName($paragraph) {
  $styleName = ""
  $styleId = $null

  try { $styleName = [string]$paragraph.Range.Style.NameLocal } catch {}
  try { $styleId = [int]$paragraph.Range.Style.ID } catch {}

  if ($styleId -ne $null -and $styleId -le -2 -and $styleId -ge -10) {
    return "Heading$((-1 * $styleId) - 1)"
  }

  $compact = $styleName -replace "\s+", ""
  if ($compact -match "^Heading([1-9])$") {
    return "Heading$($Matches[1])"
  }
  if ($compact -match "^标题([1-9])$") {
    return "Heading$($Matches[1])"
  }

  return $styleName
}

function Get-DocumentTitle($document) {
  try {
    $title = [string]$document.BuiltInDocumentProperties.Item("Title").Value
    if ($title) { return $title }
  } catch {}

  try { return [string]$document.Name } catch { return $null }
}

function Normalize-FieldText([string]$value) {
  return (($value -replace "\s+", " ").Trim())
}

function Get-Status {
  $word = Get-WordApplication
  if ($null -eq $word) {
    return @{
      ok = $true
      wordRunning = $false
      hasDocument = $false
      message = "Word is not running."
    }
  }

  if ($word.Documents.Count -lt 1) {
    return @{
      ok = $true
      wordRunning = $true
      hasDocument = $false
      message = "Word is running, but no document is open."
    }
  }

  $document = $word.ActiveDocument
  return @{
    ok = $true
    wordRunning = $true
    hasDocument = $true
    documentName = [string]$document.Name
    documentTitle = Get-DocumentTitle $document
    paragraphCount = [int]$document.Paragraphs.Count
    fieldCount = [int]$document.Fields.Count
  }
}

function Scan-Document {
  $word = Get-WordApplication
  if ($null -eq $word) {
    return @{
      ok = $false
      message = "Word is not running. Open a Word document, then scan again."
      paragraphs = @()
    }
  }

  if ($word.Documents.Count -lt 1) {
    return @{
      ok = $false
      message = "Word is running, but no document is open."
      paragraphs = @()
    }
  }

  $document = $word.ActiveDocument
  $paragraphs = New-Object System.Collections.Generic.List[object]
  $fieldIndex = 0

  for ($paragraphIndex = 1; $paragraphIndex -le $document.Paragraphs.Count; $paragraphIndex++) {
    $paragraph = $document.Paragraphs.Item($paragraphIndex)
    $fields = New-Object System.Collections.Generic.List[object]

    for ($localFieldIndex = 1; $localFieldIndex -le $paragraph.Range.Fields.Count; $localFieldIndex++) {
      $fieldIndex++
      $field = $paragraph.Range.Fields.Item($localFieldIndex)
      $code = ""
      $result = ""
      $fieldType = ""
      $rangeStart = $null
      $rangeEnd = $null

      try { $code = [string]$field.Code.Text } catch {}
      try { $result = [string]$field.Result.Text } catch {}
      try { $fieldType = [string]$field.Type } catch {}
      try { $rangeStart = [int]$field.Result.Start } catch {}
      try { $rangeEnd = [int]$field.Result.End } catch {}

      if ($rangeStart -eq $null) {
        try { $rangeStart = [int]$field.Code.Start } catch {}
      }
      if ($rangeEnd -eq $null) {
        try { $rangeEnd = [int]$field.Code.End } catch {}
      }

      $locatorId = "field:{0}:{1}:{2}:{3}" -f $fieldIndex, $rangeStart, $rangeEnd, $paragraphIndex
      $fields.Add(@{
        code = $code
        result = $result
        type = $fieldType
        locatorId = $locatorId
        fieldIndex = $fieldIndex
        rangeStart = $rangeStart
        rangeEnd = $rangeEnd
      })
    }

    $paragraphs.Add(@{
      index = $paragraphIndex
      text = [string]$paragraph.Range.Text
      styleBuiltIn = Get-StyleName $paragraph
      fields = $fields
    })
  }

  return @{
    ok = $true
    documentName = [string]$document.Name
    documentTitle = Get-DocumentTitle $document
    paragraphs = $paragraphs
  }
}

function Get-DocumentSnapshot {
  $word = Get-WordApplication
  if ($null -eq $word) {
    return @{
      ok = $false
      message = "Word is not running. Open a Word document, then scan again."
    }
  }

  if ($word.Documents.Count -lt 1) {
    return @{
      ok = $false
      message = "Word is running, but no document is open."
    }
  }

  $document = $word.ActiveDocument
  $documentKey = ""
  try { $documentKey = [string]$document.FullName } catch {}
  if (-not $documentKey) {
    $documentKey = [string]$document.Name
  }

  return @{
    ok = $true
    documentName = [string]$document.Name
    documentTitle = Get-DocumentTitle $document
    documentKey = $documentKey
    documentSaved = [bool]$document.Saved
    paragraphCount = [int]$document.Paragraphs.Count
    fieldCount = [int]$document.Fields.Count
    documentXml = [string]$document.Content.WordOpenXML
  }
}

function Navigate-ToLocation {
  $inputJson = [Console]::In.ReadToEnd()
  $payload = if ($inputJson) { $inputJson | ConvertFrom-Json } else { @{} }

  $word = Get-WordApplication
  if ($null -eq $word) {
    return @{ ok = $false; message = "Word is not running." }
  }
  if ($word.Documents.Count -lt 1) {
    return @{ ok = $false; message = "Word is running, but no document is open." }
  }

  $document = $word.ActiveDocument
  $locatorId = [string]$payload.locatorId
  $paragraphIndex = 0
  if ($payload.PSObject.Properties.Name -contains "paragraphIndex") {
    $paragraphIndex = [int]$payload.paragraphIndex
  }

  try {
    if ($locatorId -match "^zotero:(\d+):(\d+)(?::(.+))?$") {
      $targetZoteroIndex = [int]$Matches[1]
      $targetCitationId = ""
      if ($Matches.Count -gt 3 -and $Matches[3]) {
        $targetCitationId = [Uri]::UnescapeDataString([string]$Matches[3])
      }
      $targetFormattedCitation = ""
      if ($payload.PSObject.Properties.Name -contains "formattedCitation") {
        $targetFormattedCitation = Normalize-FieldText ([string]$payload.formattedCitation)
      }
      $zoteroIndex = 0

      for ($index = 1; $index -le $document.Fields.Count; $index++) {
        $field = $document.Fields.Item($index)
        $code = ""
        try { $code = [string]$field.Code.Text } catch {}

        if ($code.Contains("ZOTERO_ITEM") -or $code.Contains("CSL_CITATION")) {
          $zoteroIndex++
          $citationIdMatches = $targetCitationId -and $code.Contains($targetCitationId)
          $ordinalMatches = $zoteroIndex -eq $targetZoteroIndex
          $resultMatches = $false
          if ($ordinalMatches -and -not $targetCitationId) {
            $fieldResult = ""
            try { $fieldResult = Normalize-FieldText ([string]$field.Result.Text) } catch {}
            $resultMatches = -not $targetFormattedCitation -or $fieldResult -eq $targetFormattedCitation
          }

          if ($citationIdMatches -or ($ordinalMatches -and $resultMatches)) {
            $field.Result.Select()
            $word.Activate()
            return @{ ok = $true }
          }
        }
      }
    }
  } catch {}

  try {
    if ($locatorId -match "^field:\d+:(\d+):(\d+):(\d+)$") {
      $start = [int]$Matches[1]
      $end = [int]$Matches[2]
      $range = $document.Range($start, $end)
      $range.Select()
      $word.Activate()
      return @{ ok = $true }
    }
  } catch {}

  try {
    if ($paragraphIndex -gt 0 -and $paragraphIndex -le $document.Paragraphs.Count) {
      $document.Paragraphs.Item($paragraphIndex).Range.Select()
      $word.Activate()
      return @{ ok = $true }
    }
  } catch {}

  return @{
    ok = $false
    message = "The saved Word location is no longer valid. Scan again, then retry."
  }
}

try {
  if ($Action -eq "status") {
    Write-Json (Get-Status)
  } elseif ($Action -eq "snapshot") {
    Write-Json (Get-DocumentSnapshot)
  } elseif ($Action -eq "scan") {
    Write-Json (Scan-Document)
  } elseif ($Action -eq "navigate") {
    Write-Json (Navigate-ToLocation)
  }
} catch {
  Write-Json @{
    ok = $false
    message = $_.Exception.Message
  }
}
