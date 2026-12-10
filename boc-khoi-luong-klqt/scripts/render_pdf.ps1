# Chuyển từng trang PDF thành ảnh PNG bằng bộ đọc PDF CÓ SẴN của Windows 10 (Windows.Data.Pdf).
# Dùng khi PDF bản vẽ không trích được chữ (chữ đã bị phá thành nét) — phải nhìn ảnh để đọc số.
# Không cài thêm gì, không gửi gì ra ngoài. Chỉ ghi ảnh vào thư mục đích.
#
#   powershell -ExecutionPolicy Bypass -File render_pdf.ps1 -Pdf "<file.pdf>" -Out "<thư mục ảnh>" [-Width 1400] [-Pages "3,15,17"]
param(
  [Parameter(Mandatory = $true)][string]$Pdf,
  [Parameter(Mandatory = $true)][string]$Out,
  [int]$Width = 1400,
  [string]$Pages = ""
)
New-Item -ItemType Directory -Force $Out | Out-Null
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$m = [System.WindowsRuntimeSystemExtensions].GetMethods()
$asTask = ($m | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
$asTaskA = ($m | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' })[0]
function Await($op, [Type]$t) { $task = $asTask.MakeGenericMethod($t).Invoke($null, @($op)); $task.Wait(); $task.Result }

$f = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync((Resolve-Path $Pdf).Path)) ([Windows.Storage.StorageFile])
$doc = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($f)) ([Windows.Data.Pdf.PdfDocument])
$folder = Await ([Windows.Storage.StorageFolder]::GetFolderFromPathAsync((Resolve-Path $Out).Path)) ([Windows.Storage.StorageFolder])
$list = if ($Pages) { $Pages.Split(',') | ForEach-Object { [int]$_ - 1 } } else { 0..($doc.PageCount - 1) }
"So trang: $($doc.PageCount)"
foreach ($i in $list) {
  if ($i -lt 0 -or $i -ge $doc.PageCount) { continue }
  $pg = $doc.GetPage($i)
  $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
  $opt.DestinationWidth = $Width
  $sf = Await ($folder.CreateFileAsync(("p{0:D2}.png" -f ($i + 1)), [Windows.Storage.CreationCollisionOption]::ReplaceExisting)) ([Windows.Storage.StorageFile])
  $st = Await ($sf.OpenAsync([Windows.Storage.FileAccessMode]::ReadWrite)) ([Windows.Storage.Streams.IRandomAccessStream])
  $t = $asTaskA.Invoke($null, @($pg.RenderToStreamAsync($st, $opt))); $t.Wait()
  $st.Dispose(); $pg.Dispose()
  "Da ghi p{0:D2}.png" -f ($i + 1)
}
