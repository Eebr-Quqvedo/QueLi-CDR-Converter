param([string[]]$Files, [string]$Folder, [int]$Version)
$ErrorActionPreference = 'Stop'
try {
    $corel = New-Object -ComObject CorelDRAW.Application
    $major = [int]($corel.VersionMajor)
    if ($major -gt 0 -and $Version -ge $major) {
        throw 'Elige una versión anterior a la instalación de CorelDRAW detectada.'
    }
    $options = $corel.CreateStructSaveAsOptions()
    $options.Version = $Version
} catch {
    [pscustomobject]@{ Kind = 'Fatal'; Message = $_.Exception.Message }
    return
}

foreach ($file in $Files) {
    $name = [IO.Path]::GetFileNameWithoutExtension($file)
    $temporary = Join-Path $Folder ('.queli-' + [guid]::NewGuid().ToString('N') + '.cdr')
    $document = $null
    try {
        $documents = $corel.Documents
        for ($i = 1; $i -le $documents.Count; $i++) {
            $openPath = [string]$documents.Item($i).FullFileName
            if ($openPath -eq $file) { throw 'Cierra este documento en CorelDRAW antes de convertirlo.' }
        }

        $document = $corel.OpenDocument($file)
        $document.SaveAs($temporary, $options)
        $document.Close()
        $document = $null
        if (-not [IO.File]::Exists($temporary) -or (Get-Item -LiteralPath $temporary).Length -eq 0) {
            throw 'CorelDRAW no generó una copia válida.'
        }

        $suffix = 1
        while ($true) {
            $label = if ($suffix -eq 1) { '' } else { " ($suffix)" }
            $output = Join-Path $Folder ("${name}_v${Version}${label}.cdr")
            try {
                [IO.File]::Move($temporary, $output)
                break
            } catch {
                if (-not [IO.File]::Exists($output)) { throw }
                $suffix++
            }
        }
        [pscustomobject]@{ Kind = 'Ok'; Message = [IO.Path]::GetFileName($output) }
    } catch {
        [pscustomobject]@{ Kind = 'Error'; Message = "$([IO.Path]::GetFileName($file)) | $($_.Exception.Message)" }
    } finally {
        if ($null -ne $document) {
            try { $document.Close() } catch {}
        }
        if ([IO.File]::Exists($temporary)) {
            try { [IO.File]::Delete($temporary) } catch {}
        }
    }
}
