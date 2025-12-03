function Get-InvoicesFromFileStorage {

    param (
        [string]$DownloadDirectory
    )

    ## 1. Install the AZ Module!
    ## Install-Module -Name Az -AllowClobber -Scope CurrentUser


    ## Check if AZ Module for Powershell is installed
    if ((Get-InstalledModule -Name Az -AllVersions).Count -lt 1) {
        Write-Host "Please. Install AZ Module...

        Run this command:
        Install-Module -Name Az -AllowClobber -Scope CurrentUser
        "

        Exit 1
    }

    ## Check if Microsoft.Identity.Client Module for Powershell is installed
    if ((Get-InstalledModule -Name Microsoft.Identity.Client -AllVersions).Count -lt 1) {
        Write-Host "Please. Install AZ Module...

        Run this command:
        Install-Module -Name Microsoft.Identity.Client -AllowClobber -Scope CurrentUser
        "

        Exit 1 
    }

    if ((Get-InstalledModule -Name ImportExcel -AllVersions).Count -lt 1) {
        Write-Host "Please. Install AZ Module...

        Run this command:
        Install-Module -Name ImportExcel -AllowClobber -Scope CurrentUser
        "

        Exit 1
    }


    $isConnectedToAzure = Get-AzResourceGroup


    if($null -eq $isConnectedToAzure) 
    {
        Connect-AbpeAzure  
    } 
    
    $storageAccount = Select-AbpeAvailableStorageAccounts;

    # add a retry in case of a number higher than list
    $selectedShareName = Select-AbpeStorageShare -AzContext $storageAccount.Context;

    #Create Workspace
    $workdir = "./.abpe/raw"

    if ([String]::IsNullOrEmpty($DownloadDirectory) -eq $false){
        $workdir = $DownloadDirectory;
    }

    # Create a function that creates a workspace
    if ((Test-Path -Path $workdir) -eq $false) {
        New-Item -ItemType Directory -Name $workdir 
    }

    if ((Test-Path -Path $workdir) -eq $true) {
        Remove-Item -Path $workdir -Recurse -Force
        New-Item -ItemType Directory -Name $workdir 
    }

    Import-FilesFromAzFileStorage -AzureShareName $selectedShareName -AzureContext $storageAccount.Context -Workspace $workdir
    
}

# create a function to get all xlsx and create a csv file!

