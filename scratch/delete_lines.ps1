$path = "d:\encora\AMS\AMS - Copy\src\App.jsx"
$content = Get-Content $path
$newContent = $content[0..1314] + $content[1550..($content.Length-1)]
$newContent | Set-Content $path
