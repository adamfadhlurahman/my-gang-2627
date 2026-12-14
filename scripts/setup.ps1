$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $Root
Write-Host "Installing Python dependencies for AGY Magang Starter Kit..."
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python scripts/setup_check.py
