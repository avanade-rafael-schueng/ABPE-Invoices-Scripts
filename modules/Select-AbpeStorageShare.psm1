function Select-AbpeStorageShare
{
    param (
        $AzContext
    )

    if ($null -eq $AzContext) { throw "Az Context not found! Please connect to azure and get a new az context!" }

    $shareNames = [System.Collections.Generic.List[PSCustomObject]]::new()
    $index = 0
    foreach ($storageShare in (Get-AzStorageShare -Context $AzContext | Sort-Object -Property Name -Unique)) 
    {
        $shareNames.Add([PSCustomObject]@{
            Id = $index
            Name = $storageShare.Name
        });
        $index++
    }

    $shareNames | ForEach-Object { Write-Host "$($_.Id) - $($_.Name)" };

    $selectedShareName = Read-Host -Prompt "Choose an Azure Share Name"

    return $shareNames[$selectedShareName].Name
}