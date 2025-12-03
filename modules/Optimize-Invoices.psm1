function Optimize-InvoiceStorage {
    param (
        [string]$Path,
        [switch]$Force
    )

    try {

        if ([String]::IsNullOrEmpty($Path) -eq $false) {
            [void](Initialize-OptimizedInvoiceStorage -Path $Path)
        }
        else {
            [void](Initialize-OptimizedInvoiceStorage)
        }

        #TODO: Add workspace path argument that gets raw files to optimize
        $documents = Get-ChildItem -Path "./.abpe/raw" -Recurse -Filter "NF-*.xlsx" -File

        $documents = $documents.Where({ $_.Extension.ToLower().Contains("xlsx") })

        if ($documents.Length -le 0) {
            throw "No one document has found with pattern: $($NotasFiscaisNamePattern) !"
        }

        $invoices = Expand-InvoicesInXlsx -Paths $documents;

        [Int]$_index = 0;
        foreach ($invoice in $invoices) {
            Write-Host "Optimizing invoice $($_index) of $($invoices.Length) for CNPJ: $($invoice.'Cnpj Tomador') ..."
            $_index++

            if ($Force) {
                $outputFolder = New-OptimizedInvoiceFolder -Path $Path -Invoice $invoice -Force

                $csvLines = Get-InvoicesInObject -Invoices $invoices -Cnpj $invoice."Cnpj Tomador"

                [void](Save-InvoicesInCsv -Invoices $csvLines -Path $outputFolder -FileName "invoices.raw.csv" -Force)

                $supplierInfo = Invoke-BrazilApi -Cnpj -Value $invoice."Cnpj Tomador"
                [void](Save-DataToFile -Data $supplierInfo -Path $outputFolder -FileName "supplier.info.json" -Force)
                Start-sleep -Milliseconds 500

                $updatedInvoice = Update-DataInLinesOfInvoice -Invoices $csvLines -PathOfSourceData $supplierInfo
                [void](Save-InvoicesInCsv -Invoices $updatedInvoice -Path $outputFolder -FileName "invoices.fixed.csv" -Force)
            }

            if (-not $Force) {
                $outputFolder = New-OptimizedInvoiceFolder -Path $Path -Invoice $invoice

                $csvLines = Get-InvoicesInObject -Invoices $invoices -Cnpj $invoice."Cnpj Tomador"

                [void](Save-InvoicesInCsv -Invoices $csvLines -Path $outputFolder -FileName "invoices.raw.csv")

                $previousSupplierInfoPath = Join-Path -Path $outputFolder -ChildPath "supplier.info.json"
                if ((Test-Path -Path $previousSupplierInfoPath) -eq $false) {
                    $supplierInfo = Invoke-BrazilApi -Cnpj -Value $invoice."Cnpj Tomador"
                    [void](Save-DataToFile -Data $supplierInfo -Path $outputFolder -FileName "supplier.info.json")
                    Start-sleep -Milliseconds 500
                }

                $previousFixedInvoicesPath = Join-Path -Path $outputFolder -ChildPath "invoices.fixed.csv"
                if ((Test-Path -Path $previousFixedInvoicesPath) -eq $false) {
                    $supplierInfo = Get-Content -Path $previousSupplierInfoPath -Raw | ConvertFrom-Json
                    $updatedInvoice = Update-DataInLinesOfInvoice -Invoices $csvLines -PathOfSourceData $supplierInfo
                    [void](Save-InvoicesInCsv -Invoices $updatedInvoice -Path $outputFolder -FileName "invoices.fixed.csv")
                }

            }

            Write-Host "Updated invoices for CNPJ: $($invoice.'Cnpj Tomador') in path: $($outputFolder)"
        }
        
        Write-host "Optimization process completed successfully!"

        return $true;
    }
    catch {
        Write-Error $_
    }
}



#TODO: In Near future use only this function and remove "Save-InvoicesInCsv"
function Save-DataToFile {
    param (
        [Object]$Data,
        [String]$Path,
        [String]$FileName,
        [switch]$Force
    )

    if ($null -eq $Data) { throw "$($MyInvocation.MyCommand.Name): The Data are null!" }

    $_fileName = "not_named_file"
    if (![String]::IsNullOrEmpty($FileName)) {
        $_fileName = $FileName
    }

    
    if ($null -ne $Data) {
        $dataPath = Join-Path -Path $Path -ChildPath $_fileName

        if ($Force) {
            Set-Content -Path $dataPath -Value $Data -Force
            write-Host "Data saved in file: $($dataPath)"
            return $true;
        }

        if ((Test-Path -Path $dataPath)) {
            Write-Host "the file $($dataPath) already exists!"
            return $false;
        }

        Set-Content -Path $dataPath -Value $Data
        write-Host "Data saved in file: $($dataPath)"
        return $true;
    }

}

function Save-InvoicesInCsv {
    param (
        [PsCustomObject[]]$Invoices,
        [String]$Path,
        [String]$FileName,
        [switch]$Force
    )

    if ($null -eq $Invoices) { throw "$($MyInvocation.MyCommand.Name): The invoices are null!" }

    if ($Invoices.Length -le 0) {
        Write-Error "$($MyInvocation.MyCommand.Name): No invoices to save in CSV $($Path) - $($FileName)" 
        return $true;
    }

    $_fileName = "invoices.raw.csv"
    if (![String]::IsNullOrEmpty($FileName)) {
        $_fileName = $FileName
    }

    if ($null -ne $Invoices) {
        $csvPath = Join-Path -Path $Path -ChildPath $_fileName;

        if (((Test-Path -Path $csvPath) -and $Force -eq $false)) {
            Write-Host "The file $($csvPath) already exists!"
            return $false;
        }

        if ($Force) {
            $csvOutput = $Invoices | ConvertTo-Csv 
            Set-Content -Path $csvPath -Value $csvOutput -Force
            write-Host "Invoices saved in CSV file: $($csvPath)"
            return $true;
        }

        $csvOutput = $Invoices | ConvertTo-Csv 
        Set-Content -Path $csvPath -Value $csvOutput
        write-Host "Invoices saved in CSV file: $($csvPath)"
        return $true;
    }

    return $false;

}

#TODO: Change the name to Save. Is more concise.
function Get-InvoicesInObject {
    param (
        [PsCustomObject[]]$Invoices,
        [String]$Cnpj
    )

    #Enhance this function to save in CSV file.
    $occurrences = Find-InvoicesByProperty -Invoices $Invoices -PropertyName "Cnpj Tomador" -value $Cnpj
    return $occurrences
}

function New-OptimizedInvoiceFolder {
    param (
        [PSCustomObject]$Invoice,
        [String]$Path,
        [switch]$Force
    )

    try {

        $folderName = ""
        if (Test-IfPropertyExists -Object $Invoice -PropertyName "Cnpj Tomador") {
            $folderName = $Invoice."Cnpj Tomador"
        }

        $pathToCreate = Join-Path -Path $Path -ChildPath $folderName

        if ((Test-Path $pathToCreate) -eq $true) {
            Write-Warning "The optimized folder already exists in: $pathToCreate"
        }

        if ((Test-Path $pathToCreate) -eq $false) {
            [void](New-Item -Path $Path -Name $folderName -ItemType Directory)
        }

        if ($Force) {
            [void](New-Item -Path $Path -Name $folderName -ItemType Directory -Force)
        }

        return $pathToCreate
    }
    catch {
        Write-Error $_
    }
}

function Initialize-OptimizedInvoiceStorage {
    param (
        [String]$Path
    )

    $_path = './.abpe/invoices'
    if ([String]::IsNullOrEmpty($Path) -eq $false) {
        $_path = $Path
    }
    
    if ((Test-Path $_path) -eq $false) {
        Write-Host "Creating path in: $($Path) to optimize invoice consultation..."
        New-Item -ItemType Directory -Name $_path
        return $true
    }

    Write-Host "The optimization path already exists!: $($Path)"
    return $false
}

