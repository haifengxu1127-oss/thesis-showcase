import { execFile } from "node:child_process";
import { join } from "node:path";

const convert = `
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$bytes = [Convert]::FromBase64String([Console]::In.ReadToEnd())
$stream = [IO.MemoryStream]::new($bytes, $false)
$image = [Drawing.Image]::FromStream($stream)
try {
  $dimension = [Drawing.Imaging.FrameDimension]::Page
  $count = $image.GetFrameCount($dimension)
  if ($count -gt 6) { throw 'Too many pages' }
  for ($i=0; $i -lt $count; $i++) {
    [void]$image.SelectActiveFrame($dimension, $i)
    if ([double]$image.Width * $image.Height -gt 60000000) { throw 'Image dimensions exceed limit' }
    $scale = [Math]::Min(1.0, 1600.0 / [Math]::Max($image.Width, $image.Height))
    $bitmap = [Drawing.Bitmap]::new([Math]::Max(1,[int]($image.Width*$scale)), [Math]::Max(1,[int]($image.Height*$scale)))
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    $out = [IO.MemoryStream]::new()
    try {
      $graphics.Clear([Drawing.Color]::White)
      $graphics.DrawImage($image, 0, 0, $bitmap.Width, $bitmap.Height)
      $bitmap.Save($out, [Drawing.Imaging.ImageFormat]::Jpeg)
      [Console]::WriteLine([Convert]::ToBase64String($out.ToArray()))
    } finally { $out.Dispose(); $graphics.Dispose(); $bitmap.Dispose() }
  }
} finally { $image.Dispose(); $stream.Dispose() }
`;

export function tiffPages(data) {
  return new Promise((resolve, reject) => {
    const executable = join(process.env.SystemRoot ?? "C:\\Windows", "System32", "WindowsPowerShell", "v1.0", "powershell.exe");
    const encoded = Buffer.from(convert, "utf16le").toString("base64");
    const child = execFile(executable, ["-NoLogo", "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
      { windowsHide: true, timeout: 20000, maxBuffer: 8 * 1024 * 1024 }, (error, stdout) => {
        const pages = stdout.trim().split(/\r?\n/);
        if (error || !pages.length || pages.length > 6 || !pages.every(page => /^[A-Za-z0-9+/]+={0,2}$/.test(page))) {
          reject(new Error("TIFF conversion failed"));
        } else resolve(pages);
      });
    child.stdin.on("error", () => {});
    child.stdin.end(data);
  });
}
