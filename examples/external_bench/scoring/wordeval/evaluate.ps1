# Run WordEval's official evaluator on every rollout slot that `score.sh export` wrote, one after
# another (the README asks for sequential Word evaluation per machine), with the release manifest
# verified and the default isolated workers and 180 s per-case timeout.
#
#   .\evaluate.ps1 -WordEval C:\src\WordEval -Predictions C:\scratch\<run>\predictions
#
# Needs Windows with desktop Word installed and activated, an interactive session, and Python 3.10+
# with the checkout's requirements.txt (pywin32, psutil). The checkout must be at the commit
# `score.sh export` printed. Writes <Predictions>\..\results\r<slot>.json; copy that results\
# directory to <run dir>/score/results/ and run `score.sh summarize`.
param(
    [Parameter(Mandatory = $true)][string]$WordEval,
    [Parameter(Mandatory = $true)][string]$Predictions
)
$ErrorActionPreference = "Stop"
$WordEval = (Resolve-Path $WordEval).Path
$Predictions = (Resolve-Path $Predictions).Path
$Results = Join-Path (Split-Path $Predictions -Parent) "results"
New-Item -ItemType Directory -Force -Path $Results | Out-Null

foreach ($slot in Get-ChildItem -Directory $Predictions | Where-Object Name -Match '^r\d+$' | Sort-Object { [int]$_.Name.Substring(1) }) {
    $out = Join-Path $Results "$($slot.Name).json"
    Write-Host "== $($slot.Name) -> $out"
    python (Join-Path $WordEval "scripts\evaluate_wordeval.py") `
        --wordeval (Join-Path $WordEval "wordeval") `
        --release-manifest (Join-Path $WordEval "version.json") `
        --predictions $slot.FullName `
        --output $out
    # 2 is the evaluator's infrastructure gate (Word errors above 1%); the report is still written and
    # summarize flags it. Anything else non-zero is a failed run.
    if ($LASTEXITCODE -ne 0 -and $LASTEXITCODE -ne 2) { throw "evaluate_wordeval.py exited $LASTEXITCODE on $($slot.Name)" }
}
