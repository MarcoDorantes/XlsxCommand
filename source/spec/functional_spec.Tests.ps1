Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

BeforeAll {
    . $PSScriptRoot\functional_spec.ps1

    $module_name_or_path = 'XlsxCommand'
    $target_module_path = Get-Variable | ? Name -eq 'TARGET_MODULE_IMPORT_PATH'
    if($target_module_path)
    {
        $module_name_or_path = ${target_module_path}?.Value
        if(!($module_name_or_path -and (Test-Path $module_name_or_path)))
        {
            throw "Module path not found [$module_name_or_path]"
        }
    }
    Import-Module $module_name_or_path
}

. $PSScriptRoot\Component_level_L2XLSX.ps1
. $PSScriptRoot\Integration_level_L2XLSX.ps1