$basePath = "C:\Users\PatrickFalk\Vilt"
$images = Get-ChildItem -Path $basePath -Recurse -Include *.jpg, *.jpeg, *.png | Where-Object { -not $_.PSIsContainer }

$shell = New-Object -ComObject Shell.Application
$results = @()

foreach ($image in $images) {
    $folder = Split-Path $image.FullName
    $file = Split-Path $image.FullName -Leaf
    $folderObj = $shell.Namespace($folder)
    $item = $folderObj.ParseName($file)

    $width = $folderObj.GetDetailsOf($item, 26) # Breedte in pixels
    $height = $folderObj.GetDetailsOf($item, 27) # Hoogte in pixels

    $layout = if ([int]$width -gt [int]$height) { "Liggend" } elseif ([int]$height -gt [int]$width) { "Staand" } else { "Vierkant" }

    $results += [PSCustomObject]@{
        Bestandspad     = $image.FullName
        Bestandsnaam    = $image.Name
        Breedte         = $width
        Hoogte          = $height
        Ligging         = $layout
        Bestandsgrootte = [math]::Round($image.Length / 1KB, 2)
        Extensie        = $image.Extension
    }
}

# Exporteren naar CSV
$csvPath = "$basePath\afbeelding_metadata_shell.csv"
$results | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8

Write-Host "✅ Metadata opgeslagen in: $csvPath"
