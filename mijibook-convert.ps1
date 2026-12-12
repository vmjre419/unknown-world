# ============================================================
#  미지의 세계 · 자료 변환 도우미 (일주일에 한 번 더블클릭)
#  1) 아직 금고에 없는 PPT 목록을 받아요
#  2) 이 컴퓨터의 파워포인트(없으면 LibreOffice)로 PDF로 바꿔요 → 이 컴퓨터의 글꼴 그대로
#  3) PDF를 책방(앱스 스크립트)에 보내요
#  4) 사이트를 열어 🔒 금고 옮기기를 자동으로 시작해요 (잠그기는 사이트가 해요)
#  노션 원본은 건드리지 않아요.
# ============================================================

# ▼ 처음 한 번만 채워 주세요
$API  = 'https://script.google.com/macros/s/AKfycbwFtjrycBPRI-f5bJ5RBD8E5VtTX0eT7AhSCPR4tGsGr75maxiii8Lys-PLqOvQGhc/exec'   # 앱스 스크립트 웹 앱 주소 (…/exec 로 끝나요) — index.html의 API_URL과 같은 주소
$SITE = 'https://vmjre419.github.io/unknown-world'   # 사이트 주소 (예: https://vmjre419.github.io/)
# ▲

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
function Say($m, $c = 'Gray') { Write-Host $m -ForegroundColor $c }
function Done($m) { Say $m 'Yellow'; Read-Host '엔터를 누르면 닫혀요' | Out-Null; exit }

if (-not $API -or -not $SITE) { Done '❗ 이 파일을 메모장으로 열어 맨 위 $API 와 $SITE 를 채워 주세요.' }

$work = Join-Path $env:TEMP 'mijibook-convert'
New-Item -ItemType Directory -Force -Path $work | Out-Null
Get-ChildItem $work -File -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue

Say ''
Say '📚 미지의 세계 · 자료 변환 도우미' 'Cyan'
Say '아직 금고에 없는 PPT를 찾는 중이에요… (자료가 많으면 1~2분 걸려요)'
$todo = Invoke-RestMethod -Uri ($API + '?action=todo') -TimeoutSec 400
if (-not $todo.ok) { Done ('❗ 목록을 못 받았어요: ' + $todo.error) }
$items = @($todo.items)
if ($items.Count -eq 0) {
  Say '✅ 바꿀 PPT가 없어요. 사이트에서 금고 옮기기만 확인할게요.' 'Green'
  Start-Process ($SITE.TrimEnd('/') + '/#/vault'); Done '사이트 창이 열렸어요.'
}
Say ('바꿀 PPT ' + $items.Count + '개를 찾았어요.') 'Green'

# 변환 도구 고르기: 파워포인트 → LibreOffice
$pp = $null
try { $pp = New-Object -ComObject PowerPoint.Application; Say '🖥 파워포인트로 바꿀게요.' } catch { $pp = $null }
$soffice = @("$env:ProgramFiles\LibreOffice\program\soffice.exe", "${env:ProgramFiles(x86)}\LibreOffice\program\soffice.exe") | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
if (-not $pp -and -not $soffice) { Done '❗ 이 컴퓨터에 파워포인트나 LibreOffice가 없어요. LibreOffice(무료, libreoffice.org)를 설치하고 다시 실행해 주세요.' }
if (-not $pp) { Say '🖥 LibreOffice로 바꿀게요.' }

$ok = 0; $fail = 0; $n = 0
foreach ($it in $items) {
  $n++
  $label = "[$n/$($items.Count)] $($it.name)"
  try {
    Say ''; Say "$label — 내려받는 중…"
    $ext = [IO.Path]::GetExtension($it.name); if (-not $ext) { $ext = '.pptx' }
    $src = Join-Path $work ("$n$ext"); $pdf = Join-Path $work ("$n.pdf")
    Invoke-WebRequest -Uri $it.dl -OutFile $src -UseBasicParsing -TimeoutSec 600
    if ((Get-Item $src).Length -lt 2000) { throw '내려받은 파일이 너무 작아요 (드라이브 공유 설정을 확인해 주세요)' }

    Say "$label — PDF로 바꾸는 중…"
    if ($pp) {
      $pres = $pp.Presentations.Open($src, -1, 0, 0)   # 읽기 전용(-1), 창 없이(0)
      $pres.SaveAs($pdf, 32)                                         # 32 = PDF
      $pres.Close()
    } else {
      & $soffice --headless --convert-to pdf --outdir $work $src | Out-Null
    }
    if (-not (Test-Path $pdf)) { throw 'PDF가 만들어지지 않았어요' }
    $size = (Get-Item $pdf).Length
    if ($size -gt 35MB) { throw ('PDF가 너무 커요 (' + [math]::Round($size / 1MB) + 'MB). 사진을 줄여서 다시 저장해 주세요') }

    Say "$label — 책방에 보내는 중… ($([math]::Round($size / 1MB, 1))MB)"
    $body = @{ action = 'vaultPdf'; id = $it.id; name = $it.name; data = [Convert]::ToBase64String([IO.File]::ReadAllBytes($pdf)) } | ConvertTo-Json -Compress
    $r = Invoke-RestMethod -Uri $API -Method Post -Body ([Text.Encoding]::UTF8.GetBytes($body)) -ContentType 'text/plain; charset=utf-8' -TimeoutSec 600
    if (-not $r.ok) { throw $r.error }
    Say "$label ✅" 'Green'; $ok++
  } catch {
    Say "$label ⚠️ $($_.Exception.Message)" 'Red'; $fail++
  }
}
if ($pp) { try { $pp.Quit() } catch {} }

Say ''
Say ("PDF 만들기 끝 · 성공 $ok개" + $(if ($fail) { " · 실패 $fail개" } else { '' })) 'Cyan'
Say '이제 사이트가 열리면서 🔒 금고 옮기기가 자동으로 시작돼요. 사이트 창에서 끝날 때까지 기다려 주세요.'
Start-Process ($SITE.TrimEnd('/') + '/#/vault')
Done ''
