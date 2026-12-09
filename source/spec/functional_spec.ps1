Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

function Get-WorkFile
{
    return Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName())
}

function Clean-WorkFile($file)
{
    if(Test-Path $file)
    {
        ls $file | rm -Force
    }
    else {Write-Warning "File not found $file"}
}