function Find-InvoicesInXlsx {
    param (
        [String]$WorkspacePath,
        [String]$NotasFiscaisNamePattern,
        [String]$CnpjTomador,
        [String]$Tomador,
        [String]$Competencia
    )

    #Checking all required arguments to work
    if ([String]::IsNullOrEmpty($WorkspacePath)) { throw "The WorkspacePath argument is null or empty!" }
    # if ([String]::IsNullOrEmpty($NotasFiscaisNamePattern)) { throw "The NotasFiscaisNamePattern argument is null or empty!" }
    if ([String]::IsNullOrEmpty($CnpjTomador)) { throw "The CnpjTomador argument is null or empty!" }

    $workspacePathExists = Test-Path -Path $WorkspacePath
    if ($workspacePathExists -eq $false) { throw "The workspace path: $($WorkspacePath) doesnt exists!" }
    
    $documents;
    if ($NotasFiscaisNamePattern.Length -gt 0) { $documents = Get-ChildItem -Recurse -Filter $NotasFiscaisNamePattern -File }
    if ($NotasFiscaisNamePattern.Length -le 0) { $documents = Get-ChildItem -Recurse -Filter "NF-*.xlsx" -File }

    $documents = $documents.Where({ $_.Extension.ToLower().Contains("xlsx") })

    if ($documents.Length -le 0) {
        throw "No one document has found with pattern: $($NotasFiscaisNamePattern) !"
    }

    #Probaly this must be removed:
    # $documents = ($documents | Select-Object -Unique)

    $findByCnpjTomador = ![String]::IsNullOrEmpty($CnpjTomador);

    $findByCompetencia = ![string]::IsNullOrEmpty($Competencia);

    try {
        
        $invoices = Expand-InvoicesInXlsx -Paths $documents;
        
        if ($findByCnpjTomador) {
            $occurrences = Find-InvoicesByProperty -Invoices $invoices -PropertyName "Cnpj Tomador" -Value $CnpjTomador
            $invoices = $occurrences
        }

        if ($findByCompetencia) {
            $occurrences = Find-InvoicesByProperty -Invoices $invoices -PropertyName "Competencia" -Value $Competencia
            $invoices = $occurrences
        }

        $invoices 
    } 
    catch {
        Write-Error $_
    }
    
}

function Expand-InvoicesInXlsx {
    param 
    (
        [Object[]]$Paths
    )

    if ($Paths.Count -le 0) { throw "The Paths argument can't be empty!" }
    
    $notasFiscais = [System.Collections.Generic.HashSet[PsCustomObject]]::new()

    foreach ($path in $Paths) {

        if ((Test-Path $path) -ne $true) { throw "The file not exists!" }
        if ($true -ne $path.Extension.Contains("xlsx")) { throw "The file must be a xlsx!" }
        $lines = Import-Excel $path

        foreach ($line in $lines) {
            if (Test-IfPropertyExists -Object $line -PropertyName 'ENotasNfeLinkXml') {
                [void]$notasFiscais.Add($line);
            }
        }        
    }

    return $notasFiscais

}

function Find-InvoicesByProperty {
    [OutputType([System.Collections.Generic.List[PsCustomObject]])]
    param (
        [PsCustomObject[]]$Invoices,
        [String]$PropertyName,
        [string]$Value
    )

    try {
        $foundInvoices = [System.Collections.Generic.List[PsCustomObject]]::new(); 
        #TODO: This musst change to be foreach because Test-IfPropertyExists dont supports arrays/lists. Each object must be passed individually
        foreach ($invoice in $Invoices) {
            if (Test-IfPropertyExists -Object $invoice -PropertyName $PropertyName) {
                $hasExpectedValueAndProperty = Get-ValueOfProperty -Object $invoice -Property $PropertyName -Value $Value
                if ($null -ne $hasExpectedValueAndProperty) {
                    $foundInvoices.Add($invoice);
                }
        
            }    
        }
        return $foundInvoices
    }
    catch {

        Write-Error $_
    }

    
}

function Get-ValueOfProperty {
    param
    (
        [Object]$Object,
        [String]$Property,
        [Object]$Value
    )

    if ($null -eq $Object) { throw "Object argument cant be not null!" }
    if ([String]::IsNullOrEmpty($Property)) { throw "Property argument cant be not null!" }
    if ($null -eq $Value) { throw "Value argument can't be not null!" }
    # Debug then delete:
    if ([String]::IsNullOrEmpty($Value)) { throw "Value must be not null" }

    $objectType = $Object.GetType();

    $isPsCustomObject = $objectType.Name.ToLower().Contains("pscustomobject");
    
    if ($isPsCustomObject) {
        $_object = $Object -as [PSCustomObject];
        $targetProperty = $_object.psobject.Properties.Where({ $_.Name.ToLower().Contains($Property.ToLower()) })[0];
        $hasValue = $null -ne $targetProperty.Value
        if ($null -ne $targetProperty -and $hasValue) {
            if ($targetProperty.Value.ToString().Contains($Value)) {
                return $targetProperty.Value
            }
        }
    }

    return $null
}

#Rename this function for proper name
function Find-ObjectByPropertyAndValue {
    [OutputType([System.Collections.Generic.List[Object]])]
    param 
    (
        [Object]$Object,
        [String]$Property,
        [String]$Value
    )

    #check if object is null. The object is not string
    if ($null -eq $Object) { throw "Property must be not null" }
    if ([String]::IsNullOrEmpty($Property)) { throw "Property must be not null" }
    if ([String]::IsNullOrEmpty($Value)) { throw "Value must be not null" }

    $implementedInterfaces = $Object.GetType().GetInterfaces();

    $isEnumerable = $false
    if ($implementedInterfaces.Count -gt 0) {
        $enumerables = $implementedInterfaces.Where({ $_.Name.ToLower().Contains("enumerable") }) -as [System.Collections.Generic.List[Object]];
        if ($enumerables.Count -gt 0) { $isEnumerable = $true } 
    }

    $values = [System.Collections.Generic.List[Object]]::new()

    try {
        if ($isEnumerable) {
            foreach ($item in $Object) {
                if ($item."$($Property)"?.ToString() -eq $Value) {
                    [void]$values.Add($item);
                }
            }
            return $values
        }

        return $values
    }
    catch {
        Write-Error $_
    }
}

function Test-IfPropertyExists {
    param (
        [Object]$Object,
        [String]$PropertyName
    )

    try {

        #add possibility to run in loop and check if any object have a property specified
        
        if ($null -eq $Object) { throw "The object can't be null!" }
        if ([String]::IsNullOrEmpty($PropertyName)) { throw "The Property can't be null or empty!" }

        #TODO: Finish this:
        $isPSCustomObject = $Object.GetType().Name.ToLower().Contains("pscustomobject")
        if ($isPSCustomObject) {
            $propertiesAvailable = $Object.psobject.Properties.Where({ $_.Name.ToLower().Contains($PropertyName.ToLower()) })
            if ($propertiesAvailable.Count -gt 0) { return $true }
            return $false
        }

        $properties = $Object.GetType().GetProperties();
        $foundProperties = $properties.Where({ $_.Name.ToLower().Contains($PropertyName.ToLower()) })
        if ($foundProperties.Count -gt 0) { return $true }

        return $false
        
        #change this: Nedd consider the pscustomobject to make possible better inference of types
        $properties = ($Object | Get-Member -MemberType Properties | Where-Object { $_.Name.ToLower().Contains($PropertyName.ToLower()) })

        if ($null -eq $properties) { return $false }
        
        if ($properties.Name.ToLower().Contains($PropertyName.ToLower())) { return $true }
        return $false
    }
    catch {
        Write-Error $_
    }
    
}