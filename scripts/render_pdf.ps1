# Turns one page of a PDF into a PNG with the white page margins trimmed off (Windows 10/11, no installs needed).
param(
    [Parameter(Mandatory)][string]$Pdf,
    [Parameter(Mandatory)][string]$Png,
    [int]$Page = 1,
    [int]$Width = 2400
)
$ErrorActionPreference = "Stop"
$Pdf = (Resolve-Path -LiteralPath $Pdf).Path

Add-Type -AssemblyName System.Runtime.WindowsRuntime, System.Drawing
$methods  = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
$asResult = $methods | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
$asAction = $methods | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
function Wait-Result($op, $type) { $t = $asResult.MakeGenericMethod($type).Invoke($null, @($op)); $t.Wait(-1) | Out-Null; $t.Result }

[Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime] | Out-Null
[Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime] | Out-Null

$file = Wait-Result ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Pdf)) ([Windows.Storage.StorageFile])
$doc  = Wait-Result ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
$opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions; $opts.DestinationWidth = $Width
$mem  = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
$asAction.Invoke($null, @($doc.GetPage($Page - 1).RenderToStreamAsync($mem, $opts))).Wait(-1) | Out-Null

$net = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($mem.GetInputStreamAt(0))
$bmp = New-Object System.Drawing.Bitmap $net

# Find the box that holds everything that is not white (compiled, because a PowerShell pixel loop takes far longer)
Add-Type -TypeDefinition @"
public static class InkBox {
    public static int[] Find(int[] p, int w, int h) {
        int x0 = w, x1 = 0, y0 = h, y1 = 0;
        for (int y = 0; y < h; y++) for (int x = 0; x < w; x++)
            if ((p[y * w + x] & 0xFFFFFF) != 0xFFFFFF) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
        return new int[] { x0, y0, x1, y1 };
    }
}
"@
$rect = New-Object System.Drawing.Rectangle 0, 0, $bmp.Width, $bmp.Height
$bits = $bmp.LockBits($rect, 'ReadOnly', [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
$buf  = New-Object int[] ($bmp.Width * $bmp.Height)
[System.Runtime.InteropServices.Marshal]::Copy($bits.Scan0, $buf, 0, $buf.Length); $bmp.UnlockBits($bits)
$x0, $y0, $x1, $y1 = [InkBox]::Find($buf, $bmp.Width, $bmp.Height)
$pad = 24
$x0 = [math]::Max(0, $x0 - $pad); $y0 = [math]::Max(0, $y0 - $pad); $x1 = [math]::Min($bmp.Width - 1, $x1 + $pad); $y1 = [math]::Min($bmp.Height - 1, $y1 + $pad)
$crop = $bmp.Clone((New-Object System.Drawing.Rectangle $x0, $y0, ($x1 - $x0 + 1), ($y1 - $y0 + 1)), $bmp.PixelFormat)
$crop.Save($Png, [System.Drawing.Imaging.ImageFormat]::Png)
Write-Output "Rendered $Png ($($crop.Width) x $($crop.Height))"
$crop.Dispose(); $bmp.Dispose()
