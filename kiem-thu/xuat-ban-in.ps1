# Xuất bản in (PDF → PNG) của tài liệu THỬ đang mở trên desktop ẩn, để xem bằng mắt mà không điều khiển màn hình.
#   powershell -File kiem-thu/xuat-ban-in.ps1 -App Word|Excel -Ra <tệp .pdf> [-Trang 1]
# Tự chạy bên trong desktop ẩn "aidn-thu" (lệnh COM từ desktop chính không với tới Office ở đó). Chỉ nhận tài liệu có tên
# bắt đầu bằng "aidn-thu-"; Word xuất bản "cuối cùng" (không hiện đánh dấu sửa đổi). PNG cùng tên, thêm "-<trang>.png".
param([ValidateSet("Word", "Excel")][string]$App = "Word", [string]$Ra = "", [int]$Trang = 1, [switch]$BenTrong)
$ErrorActionPreference = 'Stop'
if (-not $Ra) { throw "Thiếu -Ra <tệp .pdf>" }
if (-not $BenTrong) {
  $log = "$Ra.log"
  Remove-Item $log, $Ra -ErrorAction SilentlyContinue
  $ps = Join-Path $PSHOME 'powershell.exe'
  $lenh = "& '$PSCommandPath' -App $App -Ra '$Ra' -Trang $Trang -BenTrong *> '$log'"
  & (Join-Path $PSScriptRoot 'desktop-rieng.ps1') -Lenh $ps -ThamSo "-NoProfile -ExecutionPolicy Bypass -Command `"$lenh`"" | Out-Null
  for ($i = 0; $i -lt 90 -and -not (Select-String -Path $log -Pattern '^(XONG|LOI)' -Quiet -ErrorAction SilentlyContinue); $i++) { Start-Sleep -Seconds 1 }
  Get-Content $log -ErrorAction SilentlyContinue
  if (-not (Test-Path $Ra)) { exit 1 }
  $png = [IO.Path]::ChangeExtension($Ra, $null).TrimEnd('.')
  python -c "import sys,pypdfium2 as p; d=p.PdfDocument(sys.argv[1]); n=len(d); [d[i].render(scale=1.6).to_pil().save(f'{sys.argv[2]}-{i+1}.png') for i in range(min(n,int(sys.argv[3])))]; print('PNG', min(n,int(sys.argv[3])), 'trang /', n)" $Ra $png $Trang
  exit 0
}
try {
  if ($App -eq "Word") {
    $w = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
    $d = $w.ActiveDocument
    if ($d.Name -notlike 'aidn-thu-*') { throw "Tài liệu đang mở không phải tệp thử: $($d.Name)" }
    $v = $d.ActiveWindow.View
    $v.RevisionsFilter.Markup = 0   # wdRevisionsMarkupNone
    $v.RevisionsFilter.View = 0     # wdRevisionsViewFinal
    $d.ExportAsFixedFormat($Ra, 17) # wdExportFormatPDF
  } else {
    $x = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
    $b = $x.ActiveWorkbook
    if ($b.Name -notlike 'aidn-thu-*') { throw "Sổ tính đang mở không phải tệp thử: $($b.Name)" }
    $b.ActiveSheet.ExportAsFixedFormat(0, $Ra) # xlTypePDF, sheet đang mở
  }
  "XONG $Ra"
} catch { "LOI $($_.Exception.Message)" }
