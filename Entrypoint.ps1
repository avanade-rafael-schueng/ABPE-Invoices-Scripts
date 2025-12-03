Import-Module "./modules/Select-AbpeAvailableStorageAccounts.psm1" 
Import-Module "./modules/Import-FilesFromAzFileStorage.psm1"
Import-Module "./modules/Get-InvoicesFromFileStorage.psm1"
Import-Module "./modules/Select-AbpeStorageShare.psm1"
Import-Module "./modules/Repair-NFEasyInputFile.psm1"
Import-Module "./modules/Find-InvoicesInXlsx.psm1"
Import-Module "./modules/Invoke-WebBrazilApi.psm1"
Import-Module "./modules/Optimize-Invoices.psm1"
Import-Module "./modules/Connect-AbpeAzure.psm1"
Import-Module "./modules/Update-Invoice.psm1"
Import-Module "./modules/Repair-Data.psm1"
Import-Module "./DTOs/InvoiceDTO.psm1"
Import-Module "./modules/Start-GUI.psm1"

Start-GUI;

# TODO: Change cmdlets from "Get-ABPENotasFiscais" to "Get-NFEasyNotasFiscais". is more concise
# Connect-AbpeAzure 
# Get-InvoicesFromFileStorage

#$notasFiscais = Find-InvoicesInXlsx -WorkspacePath "./.abpe/raw" -CnpjTomador 28763819000200 -Competencia "28/06/2025"
#$notasFiscais;

# Optimize-InvoiceStorage -Path "./.abpe/invoices"

# Repair-NFEasyInputFile -InputFilePath "./NF-2025-11-28-Cpfl.xlsx" -OptimizedFolder "./.abpe/invoices" -OutputFileName "./NF-2025-11-28-cpfl-repaired.xlsx"