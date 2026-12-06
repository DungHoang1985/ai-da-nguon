# Mở Word, Excel hoặc PowerPoint với một tệp thử kèm cổng gỡ lỗi WebView2 (để kiem-thu/cdp.mjs điều khiển khung add-in).
# Mặc định mở trên DESKTOP RIÊNG, không hiện lên màn hình đang làm việc; thêm -HienLen để mở trên desktop chính (phải hỏi anh trước).
#   powershell -File kiem-thu/mo-office.ps1 -Tep <tệp thử> [-Cong 9229]      mở tệp (ứng dụng theo đuôi tệp: .docx, .xlsx, .pptx)
#   powershell -File kiem-thu/mo-office.ps1 -Dong                            chỉ đóng các ứng dụng Office đang mở tệp thử (không lưu)
# An toàn: nếu Word, Excel hoặc PowerPoint đang mở tài liệu KHÔNG phải tệp thử thì dừng, không đóng gì (hỏi người dùng trước).
# Tệp thử = tệp có tên bắt đầu bằng "aidn-thu-" hoặc "tham-do-". Mọi ứng dụng Office phải đóng hết trước khi mở
# (WebView2 chỉ nhận cổng gỡ lỗi lúc khởi động; ba ứng dụng dùng chung một cổng).
param([string]$Tep = "", [int]$Cong = 9229, [switch]$Dong, [switch]$HienLen)
$ErrorActionPreference = 'Stop'

# MẶC ĐỊNH: Office thử chạy trên DESKTOP RIÊNG (desktop Win32 ẩn "aidn-thu", xem desktop-rieng.ps1) — không hiện cửa sổ lên màn hình anh Dũng,
# không giành bàn phím, chuột (quy định 17/11/2026). Đã đo: khung add-in tải bình thường, hẹn giờ không bị bóp, Tự kiểm tra Word 37/37.
# Cả phần đóng lẫn phần mở đều chạy BÊN TRONG desktop đó (lệnh COM từ desktop chính không với tới Office nằm ở desktop ẩn).
# -HienLen: mở ngay trên desktop chính như trước — chỉ dùng khi anh đã đồng ý cho đúng lần đó (ví dụ cần điều khiển màn hình).
if (-not $HienLen -and -not $env:AIDN_DESKTOP_AN) {
  # Office chỉ chạy một bản mỗi phiên Windows: anh đang mở Office trên desktop chính thì không mở bản thử được, và không đụng gì của anh.
  $cuaAnh = @(Get-Process winword, excel, powerpnt -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 } | ForEach-Object { $_.ProcessName })
  if ($cuaAnh.Count -gt 0) { Write-Output "DUNG: tren desktop chinh dang mo $($cuaAnh -join ', '). Office chi chay mot ban moi phien nen khong mo ban thu duoc. Khong dong gi."; exit 2 }
  $log = Join-Path $env:TEMP ("aidn-mo-office-" + [Guid]::NewGuid().ToString('N') + ".log")
  $lenh = "& '$PSCommandPath'"
  if ($Tep) { $lenh += " -Tep '$((Resolve-Path $Tep).Path)'" }
  $lenh += " -Cong $Cong"
  if ($Dong) { $lenh += " -Dong" }
  $lenh += " *> '$log'; ('MA=' + `$LASTEXITCODE) >> '$log'"
  $env:AIDN_DESKTOP_AN = '1'
  $ps = Join-Path $PSHOME 'powershell.exe'
  & (Join-Path $PSScriptRoot 'desktop-rieng.ps1') -Lenh $ps -ThamSo "-NoProfile -ExecutionPolicy Bypass -Command `"$lenh`"" | Out-Null
  $ma = 1
  for ($i = 0; $i -lt 150; $i++) {
    Start-Sleep -Seconds 1
    if ((Test-Path $log) -and ((Get-Content $log -ErrorAction SilentlyContinue) -match '^MA=')) { break }
  }
  if (Test-Path $log) {
    foreach ($l in (Get-Content $log)) { if ($l -match '^MA=(\d*)') { if ($Matches[1]) { $ma = [int]$Matches[1] } else { $ma = 0 } } elseif ($l) { Write-Output $l } }
    Remove-Item $log -ErrorAction SilentlyContinue
  } else { Write-Output "Khong thay ket qua tu desktop rieng." }
  exit $ma
}

function La-Tep-Thu($name) { return ($name -match '^(aidn-thu-|tham-do-)') }
function Cho-Thoat($proc) {
  for ($i = 0; $i -lt 90 -and (Get-Process $proc -ErrorAction SilentlyContinue); $i++) { Start-Sleep -Milliseconds 500 }
  return -not (Get-Process $proc -ErrorAction SilentlyContinue)
}

# Word
if (Get-Process winword -ErrorAction SilentlyContinue) {
  $w = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
  $names = @($w.Documents | ForEach-Object { $_.Name })
  # Tài liệu ẩn (không có cửa sổ, không tên) do công cụ so sánh phiên bản dựng từ tệp đính kèm: không phải tài liệu của người dùng
  $la = @($w.Documents | Where-Object { $_.Windows.Count -gt 0 -and -not (La-Tep-Thu $_.Name) } | ForEach-Object { $_.Name })
  if ($la.Count -gt 0) { Write-Output "DUNG: Word dang mo tai lieu khong phai tep thu: $($la -join ', '). Khong dong."; exit 2 }
  foreach ($d in @($w.Documents)) { $d.Close(0) }   # 0 = không lưu
  if ($w.Documents.Count -ne 0) { Write-Output "DUNG: Word con tai lieu chua dong duoc."; exit 2 }
  $w.Quit(0)
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w)
  if (-not (Cho-Thoat winword)) { Write-Output "DUNG: Word chua thoat han."; exit 2 }
  Write-Output "Da dong Word (tep thu: $($names -join ', '), khong luu)."
}
# Excel
if (Get-Process excel -ErrorAction SilentlyContinue) {
  $x = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
  $names = @($x.Workbooks | ForEach-Object { $_.Name })
  $la = @($names | Where-Object { -not (La-Tep-Thu $_) })
  if ($la.Count -gt 0) { Write-Output "DUNG: Excel dang mo so tinh khong phai tep thu: $($la -join ', '). Khong dong."; exit 2 }
  $x.DisplayAlerts = $false
  foreach ($b in @($x.Workbooks)) { $b.Close($false) }
  if ($x.Workbooks.Count -ne 0) { Write-Output "DUNG: Excel con so tinh chua dong duoc."; exit 2 }
  $x.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)
  # Excel sau Quit hay còn một tiến trình ẩn: đã chắc không còn sổ tính nào thì mới kết thúc tiến trình
  if (-not (Cho-Thoat excel)) { Get-Process excel -ErrorAction SilentlyContinue | Stop-Process -Force; [void](Cho-Thoat excel) }
  Write-Output "Da dong Excel (tep thu: $($names -join ', '), khong luu)."
}
# PowerPoint
if (Get-Process powerpnt -ErrorAction SilentlyContinue) {
  $p = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
  $names = @($p.Presentations | ForEach-Object { $_.Name })
  $la = @($names | Where-Object { -not (La-Tep-Thu $_) })
  if ($la.Count -gt 0) { Write-Output "DUNG: PowerPoint dang mo bai khong phai tep thu: $($la -join ', '). Khong dong."; exit 2 }
  foreach ($d in @($p.Presentations)) { $d.Saved = -1; $d.Close() }
  if ($p.Presentations.Count -ne 0) { Write-Output "DUNG: PowerPoint con bai chua dong duoc."; exit 2 }
  $p.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($p)
  # PowerPoint sau Quit hay treo thêm 45–75 giây rồi mới tự thoát (25–26/11/2026: ba lần "chua thoat han", nhả COM + GC không đủ).
  # Đã chắc không còn bài nào (kiểm Presentations.Count ở trên) thì kết thúc tiến trình, như Excel.
  $d = $null; $p = $null
  [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
  if (-not (Cho-Thoat powerpnt)) { Get-Process powerpnt -ErrorAction SilentlyContinue | Stop-Process -Force; [void](Cho-Thoat powerpnt) }
  if (Get-Process powerpnt -ErrorAction SilentlyContinue) { Write-Output "DUNG: PowerPoint chua thoat han."; exit 2 }
  Write-Output "Da dong PowerPoint (tep thu: $($names -join ', '), khong luu)."
}
if ($Dong) { exit 0 }
if (-not $Tep) { Write-Output "Thieu -Tep"; exit 1 }
$full = (Resolve-Path $Tep).Path
if (-not (La-Tep-Thu (Split-Path $full -Leaf))) { Write-Output "Ten tep thu phai bat dau bang aidn-thu- hoac tham-do-"; exit 1 }
$exe = switch -Regex ($full) { '\.docx$' { 'winword.exe' } '\.xlsx$' { 'excel.exe' } '\.pptx$' { 'powerpnt.exe' } default { '' } }
if (-not $exe) { Write-Output "Tep phai la .docx, .xlsx hoac .pptx"; exit 1 }

# 6/12/2026: Office thử bị tắt cưỡng bức (treo) thì lần mở sau hỏi "couldn't start last time… start in safe mode?" — hộp thoại nằm trên
# desktop ẩn, không ai thấy, khung add-in không lên và -Dong treo ở GetActiveObject. Đã gặp hai lần (hàng đợi so sánh bài khó, phát hành 4.23.1).
# Trả lời No (IDNO = 7) — CHỈ khi đang chạy trong desktop ẩn và hộp thoại đúng là câu hỏi safe mode.
function Tra-Loi-Safe-Mode {
  if ($env:AIDN_DESKTOP_AN -ne '1') { return }
  try {
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes -ErrorAction Stop
    if (-not ('AidnU.W' -as [type])) { Add-Type -Name W -Namespace AidnU -MemberDefinition '[DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);' }
    $root = [Windows.Automation.AutomationElement]::RootElement
    $ds = $root.FindAll([Windows.Automation.TreeScope]::Children, (New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ClassNameProperty, '#32770')))
    foreach ($d in $ds) {
      $ten = $d.Current.Name
      if ($ten -notmatch '^Microsoft (Word|Excel|PowerPoint)$') { continue }
      $chu = ($d.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition) | ForEach-Object { $_.Current.Name }) -join ' '
      if ($chu -match 'safe mode') { [void][AidnU.W]::PostMessage([IntPtr]$d.Current.NativeWindowHandle, 0x111, [IntPtr]7, [IntPtr]::Zero); Write-Output "Da tra loi No cho hop thoai safe mode ($ten)" }
    }
  } catch { }
}

$env:WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS = "--remote-debugging-port=$Cong --remote-allow-origins=http://127.0.0.1:$Cong,http://localhost:$Cong"
Start-Process $exe -ArgumentList "`"$full`""
for ($i = 0; $i -lt 90; $i++) {
  Start-Sleep -Seconds 1
  if ($i -lt 30) { Tra-Loi-Safe-Mode }
  try {
    $list = (Invoke-WebRequest -UseBasicParsing "http://127.0.0.1:$Cong/json/list" -TimeoutSec 2).Content
    if ($list -match 'taskpane\.html') {
      # Word đang thu nhỏ cửa sổ thì Office.js từ chối chèn nhận xét (AccessDenied) và ô điền mẫu (GeneralException) — đã đo 16/11/2026:
      # đưa cửa sổ về trạng thái thường trước khi chạy bài thử.
      if ($exe -eq 'winword.exe') { try { $ww = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application'); if ($ww.WindowState -eq 2) { $ww.WindowState = 0 } } catch { } }
      Write-Output "San sang: khung add-in da mo sau $($i + 1) giay (cong $Cong)."; exit 0
    }
  } catch { }
}
Write-Output "Chua thay khung add-in sau 90 giay."
exit 1
