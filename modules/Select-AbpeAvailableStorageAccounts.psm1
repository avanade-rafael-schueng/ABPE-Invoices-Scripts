function Get-AllStorageAccountsAvailable 
{
    $storageAccountsAvailable = [System.Collections.Generic.List[PSCustomObject]]::new()
    $index = 0
    $AzAllStorageAccounts = Get-AzStorageAccount;
    foreach ($storageAccount in $AzAllStorageAccounts) 
    {
        $storageAccountsAvailable.Add([PSCustomObject]@{
            Id = $index
            StorageAccountName = $storageAccount.StorageAccountName
            ResourceGroup = $storageAccount.ResourceGroupName
        });
        $index++;
    }

    return $storageAccountsAvailable;
}


function Select-AbpeAvailableStorageAccounts 
{
    
    $storageAccountsAvailable =  Get-AllStorageAccountsAvailable;
    Write-Host "Please, choose a azure storage account:"
    
    $storageAccountsAvailable | ForEach-Object { Write-Host "$($_.Id) - $($_.StorageAccountName) - $($_.ResourceGroup)" }
    
    # add a retry in case of a number higher than list
    $selectedStorageAccount = Read-Host -Prompt "Write an Id"

    $storageAccount = Get-AzStorageAccount -ResourceGroupName $storageAccountsAvailable[$selectedStorageAccount].ResourceGroup -Name $storageAccountsAvailable[$selectedStorageAccount].StorageAccountName

    return $storageAccount

}



