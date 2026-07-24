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
	Write-Host "仮想環境が見つかりません。作成します: $projectRoot\venv"
	py -m venv (Join-Path $projectRoot "venv")
	if ($LASTEXITCODE -ne 0 -or -not (Test-Path $pythonExe)) {
		Write-Error "仮想環境の作成に失敗しました。手動で作成してください (例: py -m venv venv)"
		exit 1
	}
}

# 依存パッケージ (fastapi 等) が入っているか確認し、無ければインストール
& $pythonExe -c "import fastapi, uvicorn" 2>$null
if ($LASTEXITCODE -ne 0) {
	Write-Host "依存パッケージをインストールしています..."
	$requirements = Join-Path $projectRoot "requirements-web.txt"
	& $pythonExe -m pip install --upgrade pip
	& $pythonExe -m pip install -r $requirements
	if ($LASTEXITCODE -ne 0) {
		Write-Error "依存パッケージのインストールに失敗しました。"
		exit 1
	}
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
