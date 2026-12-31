# 从本次分发的开放字体绘制预览。二进制格式与 ComboBoxFonts.js 的灰度游程解码器对应。
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$names = 'Carlito','Droid Sans Fallback','Liberation Mono','Liberation Sans','Liberation Serif'
$files = 'crosextra/Carlito-Regular.ttf','droid/DroidSansFallbackFull.ttf','liberation/LiberationMono-Regular.ttf','liberation/LiberationSans-Regular.ttf','liberation/LiberationSerif-Regular.ttf'
$collection = [Drawing.Text.PrivateFontCollection]::new()
foreach ($file in $files) { $collection.AddFontFile((Resolve-Path "sdk/core-fonts/$file").Path) }
try {
    foreach ($scale in 1,1.25,1.5,1.75,2) {
        $width = [int](300*$scale)
        $height = [int](28*$scale)
        $bmp = [Drawing.Bitmap]::new($width, $height*$names.Count)
        $g = [Drawing.Graphics]::FromImage($bmp)
        $g.TextRenderingHint = [Drawing.Text.TextRenderingHint]::AntiAliasGridFit
        $g.Clear([Drawing.Color]::Black)
        try {
            for ($i=0; $i -lt $names.Count; $i++) {
                $family = $collection.Families | Where-Object Name -eq $names[$i] | Select-Object -First 1
                if (!$family) { throw "未找到字体 $($names[$i])" }
                $font = [Drawing.Font]::new($family, [float](16*$scale), [Drawing.FontStyle]::Regular, [Drawing.GraphicsUnit]::Pixel)
                try {
                    $g.DrawString($names[$i],$font,[Drawing.Brushes]::White,[float]3,[float]($height*$i+3*$scale))
                } finally { $font.Dispose() }
            }
            $g.Flush()
            $data = [Collections.Generic.List[byte]]::new()
            foreach ($n in $width,$height,$names.Count) { $data.AddRange([BitConverter]::GetBytes([Net.IPAddress]::HostToNetworkOrder([int]$n))) }
            $zeros=0
            for ($y=0; $y -lt $bmp.Height; $y++) {
                for ($x=0; $x -lt $bmp.Width; $x++) {
                    $alpha=$bmp.GetPixel($x,$y).R
                    if (!$alpha -and $zeros -lt 255) { $zeros++; continue }
                    if ($zeros) { $data.Add(0); $data.Add($zeros); $zeros=0 }
                    if ($alpha) { $data.Add($alpha) } else { $zeros=1 }
                }
            }
            if ($zeros) { $data.Add(0); $data.Add($zeros) }
            $suffix=if($scale -eq 1){''}else{"@" + $scale.ToString([Globalization.CultureInfo]::InvariantCulture) + "x"}
            foreach ($region in '', '_ea') {
                [IO.File]::WriteAllBytes((Join-Path $PWD "sdk/sdkjs/common/Images/fonts_thumbnail$region$suffix.png.bin"),$data.ToArray())
            }
        } finally { $g.Dispose(); $bmp.Dispose() }
    }
} finally { $collection.Dispose() }
