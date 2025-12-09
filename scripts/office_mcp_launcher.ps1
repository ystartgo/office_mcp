Param(
  [string]$Subcmd = "probe"
)

Function WriteJson($obj) {
  $obj | ConvertTo-Json -Compress | Write-Output
}

$conda = $Env:CONDA_EXE
If (-not $conda) {
  $c = Get-Command conda -ErrorAction SilentlyContinue
  If ($c) { $conda = $c.Path }
}

if (-not $conda) {
  $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
  $rootDir = Split-Path -Parent $scriptDir
  $venvDir = Join-Path $rootDir ".office_mcp_venv"
  $python = $Env:PYTHON
  if (-not $python) {
    $p = Get-Command py -ErrorAction SilentlyContinue
    if ($p) { $python = $p.Path }
  }
  if (-not $python) {
    $p = Get-Command python -ErrorAction SilentlyContinue
    if ($p) { $python = $p.Path }
  }
  if (-not $python) {
    WriteJson @{ ok = $false; error = "Python not found"; hint = "Install Python 3.11+ or Anaconda" }
    Exit 1
  }

  if (-not (Test-Path $venvDir)) {
    & $python -m venv $venvDir | Out-Null
    & "$venvDir\Scripts\python.exe" -m pip install --upgrade pip | Out-Null
  }
  & "$venvDir\Scripts\python.exe" -m pip install pywin32 "mcp[cli]" | Out-Null

  Push-Location $rootDir
  if ($Subcmd -eq "run-stdio") {
    & "$venvDir\Scripts\python.exe" -m mcp_office.mcp_server
    Pop-Location
    Exit 0
  } else {
    $out = & "$venvDir\Scripts\python.exe" -m mcp_office.cli $Subcmd
    Pop-Location
    Write-Output $out
    Exit 0
  }
}

Try {
  $envsJson = & $conda env list --json
  $envs = $envsJson | ConvertFrom-Json
} Catch {
  $envs = @{ envs = @() }
}

$exists = $false
ForEach ($e in $envs.envs) {
  If ($e -match "office-mcp") { $exists = $true }
}

If (-not $exists) {
  & $conda create -y -n office-mcp python=3.11 | Out-Null
}

Try {
  $plistJson = & $conda list -n office-mcp --json
  $plist = $plistJson | ConvertFrom-Json
} Catch {
  $plist = @()
}

$hasPywin32 = $false
ForEach ($p in $plist) {
  If ($p.name -eq "pywin32") { $hasPywin32 = $true }
}

If (-not $hasPywin32) {
  & $conda install -y -n office-mcp -c conda-forge pywin32 | Out-Null
}

# Ensure MCP Python SDK
Try {
  $mcpList = & $conda run -n office-mcp pip show mcp
  $hasMcp = $LASTEXITCODE -eq 0
} Catch {
  $hasMcp = $false
}
If (-not $hasMcp) {
  & $conda run -n office-mcp pip install "mcp[cli]" | Out-Null
}

Push-Location $rootDir
If ($Subcmd -eq "run-stdio") {
  & $conda run -n office-mcp python -m mcp_office.mcp_server
} Else {
  $out = & $conda run -n office-mcp python -m mcp_office.cli $Subcmd
  Write-Output $out
}
Pop-Location

