param(
	[switch]$Reload
)

# 画像解析デモ Web版 起動スクリプト
# 使い方: プロジェクトルート(imageanalyze_web)で  .\run.ps1
#         自動リロードを使う場合は .\run.ps1 -Reload
$projectRoot = $PSScriptRoot
$workspaceParent = Split-Path -Parent $projectRoot
$pythonExe = Join-Path $projectRoot "venv\Scripts\python.exe"

if (-not (Test-Path $pythonExe)) {
	Write-Error "Python が見つかりません: $pythonExe"
	Write-Error "先に仮想環境を作成してください (例: py -m venv venv)"
	exit 1
}

# package import を成立させるため、親ディレクトリをカレントにして起動
Set-Location $workspaceParent

$uvicornArgs = @(
	"imageanalyze_web.main:app",
	"--host", "0.0.0.0",
	"--port", "8000"
)

if ($Reload) {
	# Windows では監視範囲を絞ると reloader が安定しやすい
	$uvicornArgs += @("--reload", "--reload-dir", $projectRoot)
}

& $pythonExe -m uvicorn @uvicornArgs
