# 画像解析デモ Web版 起動スクリプト
# 使い方: プロジェクトルート(imageanalyze_web)で  .\run.ps1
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
& $pythonExe -m uvicorn imageanalyze_web.main:app --host 127.0.0.1 --port 8000 --reload
