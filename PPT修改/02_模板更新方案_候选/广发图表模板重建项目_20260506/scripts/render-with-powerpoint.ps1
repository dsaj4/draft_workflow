$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$pptPath = Join-Path $root 'outputs\gf_template_rebuild_test.pptx'
$outDir = Join-Path $root 'outputs\rendered'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

$pp = New-Object -ComObject PowerPoint.Application
try {
  $pres = $pp.Presentations.Open((Resolve-Path $pptPath).Path, $true, $false, $false)
  foreach ($i in 1..$pres.Slides.Count) {
    $path = Join-Path $outDir ("slide{0:D2}.png" -f $i)
    $pres.Slides.Item($i).Export($path, 'PNG', 1920, 1080) | Out-Null
  }
  $pres.Close()
}
finally {
  $pp.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null
}

$env:GF_TEMPLATE_ROOT = $root
@'
from PIL import Image, ImageDraw
from pathlib import Path
import os

root = Path(os.environ['GF_TEMPLATE_ROOT'])
imgs = []
for p in sorted((root / 'outputs' / 'rendered').glob('slide*.png')):
    im = Image.open(p).convert('RGB')
    im.thumbnail((960, 540))
    imgs.append((p.name, im.copy()))

canvas = Image.new('RGB', (1920, 1080), 'white')
for idx, (name, im) in enumerate(imgs):
    x = (idx % 2) * 960
    y = (idx // 2) * 540
    canvas.paste(im, (x, y))
    d = ImageDraw.Draw(canvas)
    d.rectangle([x, y, x + 160, y + 28], fill='white')
    d.text((x + 8, y + 6), name, fill='black')
canvas.save(root / 'outputs' / 'gf_template_rebuild_montage.png')

ref_dir = root / 'reference' / 'render_updated'
if ref_dir.exists():
    pairs = []
    for idx in range(4):
        ref = Image.open(ref_dir / f'slide{19 + idx:02d}.png').convert('RGB')
        reb = Image.open(root / 'outputs' / 'rendered' / f'slide{idx + 1:02d}.png').convert('RGB')
        ref.thumbnail((640, 360))
        reb.thumbnail((640, 360))
        pairs.append((ref.copy(), reb.copy(), f'Reference slide {19 + idx}', f'Rebuild slide {idx + 1}'))
    canvas = Image.new('RGB', (1280, 1440), 'white')
    d = ImageDraw.Draw(canvas)
    for row, (ref, reb, l1, l2) in enumerate(pairs):
        y = row * 360
        canvas.paste(ref, (0, y))
        canvas.paste(reb, (640, y))
        d.rectangle([0, y, 210, y + 24], fill='white')
        d.text((8, y + 5), l1, fill='black')
        d.rectangle([640, y, 850, y + 24], fill='white')
        d.text((648, y + 5), l2, fill='black')
    canvas.save(root / 'outputs' / 'reference_vs_rebuild_comparison.png')
'@ | python -

Write-Output "Rendered to $outDir"
