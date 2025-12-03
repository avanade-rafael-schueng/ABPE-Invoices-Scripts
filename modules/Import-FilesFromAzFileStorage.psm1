function Import-FilesFromAzFileStorage {
    param (
        $AzureContext,
        $AzureShareName,
        $Workspace,
        [string]$Path
    )

    try 
    {
        Write-Host "Searching for files in $($Path)"

        if ((Test-Path -Path $Workspace) -eq $false) 
        {
            Write-Host "Creating the workspace folder in $($Workspace)"
            New-Item -ItemType Directory -Name $Workspace
        }


        $storageObjects;
        if ($Path.Length -gt 0) 
        {
           $storageObjects = Get-AzStorageFile -ShareName $AzureShareName -Context $AzureContext -Path $Path | Get-AzStorageFile;
        }

        if ($Path.Length -le 0) 
        {
            $storageObjects = Get-AzStorageFile -ShareName $AzureShareName -Context $AzureContext
        }


        foreach ($storageObject in $storageObjects) 
        {
            if ($storageObject.ListFileProperties.IsDirectory) 
            {
                $newPath = Join-Path -Path $Workspace -ChildPath $storageObject.Name;
                Write-Host "Creating a new path: $($newPath)"
                New-Item -ItemType Directory -Path $newPath -Force | Out-Null
                Import-FilesFromAzFileStorage -AzureContext $AzureContext -AzureShareName $AzureShareName -Workspace $newPath -Path $storageObject.Name
            }

            if ($storageObject.ListFileProperties.IsDirectory -eq $false) 
            {
                Write-Host "Downloading the file $($storageObject.ShareFileClient.Path) to $($Workspace)";
                Get-AzStorageFileContent -ShareName $AzureShareName -Path $storageObject.ShareFileClient.Path -Destination $Workspace -Context $AzureContext | Out-Null;
            }
        }
    }
    catch 
    {
        Write-Error "Failed to download: $($Path) to $($Workspace)"
        Write-Error $_
    }

}