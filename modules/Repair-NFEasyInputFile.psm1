function Repair-NFEasyInputFile {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [string]$InputFilePath,

        [Parameter(Mandatory = $true)]
        [string]$OptimizedFolder,
        
        [Parameter(Mandatory = $true)]
        [string]$OutputFileName
    )

    try {

        if (-not [System.String]::IsNullOrEmpty($InputFilePath)) {
            if (-not (Test-Path -Path $InputFilePath)) {
                throw "The input file path '$InputFilePath' does not exist."
            }
        }

        if (-not [System.String]::IsNullOrEmpty($OptimizedFolder)) {
            if (-not (Test-Path -Path $OptimizedFolder)) {
                throw "The input file path '$OptimizedFolder' does not exist."
            }
        }

        $inputInvoices = Import-Excel $InputFilePath

        $inputInvoices = $inputInvoices | Where-Object { $null -ne $_."Cnpj Tomador" }

        [System.Collections.Generic.List[PSCustomObject]]$updatedInvoices = @();

        foreach ($inputInvoice in $inputInvoices) {
            $cnpjTomador = $inputInvoice."Cnpj Tomador"
            $supplierInfoPath = Join-Path -Path $OptimizedFolder -ChildPath "$cnpjTomador\supplier.info.json"

            if (-not (Test-Path -Path $supplierInfoPath)) {
                Write-Warning "No optimized Supplier info: $supplierInfoPath. Generating a new one..."

                Write-Host "Downloading supplier info for CNPJ: $($inputInvoice.'Cnpj Tomador') ..."
                $supplierInfoJSON = Invoke-BrazilApi -Cnpj -Value $inputInvoice."Cnpj Tomador"
                Start-Sleep -Milliseconds 250
                $optimizedOutputFolder = New-OptimizedInvoiceFolder -Path $OptimizedFolder -Invoice $inputInvoice

                # $supplierSaveInfoPath = Join-Path -Path $OptimizedOutputFolder -ChildPath "$cnpjTomador"
                [void](Save-DataToFile -Data $supplierInfoJSON -Path $optimizedOutputFolder -FileName "supplier.info.json" -Force)

                $supplierInfo = ConvertFrom-Json $supplierInfoJSON

                Write-Host "Repairing invoice for CNPJ: $($inputInvoice.'Cnpj Tomador') ..."
                $updatedInvoice = Repair-InvoiceLine -Invoice $inputInvoice -SupplierInfo $supplierInfo
                $updatedInvoices.Add($updatedInvoice)                
            }
            else {
                Write-Host "Found optimized folder to: $supplierInfoPath. ..."
                $supplierInfoContent = Get-Content -Path $supplierInfoPath -Raw
                $supplierInfo = ConvertFrom-Json $supplierInfoContent

                Write-Host "Repairing invoice for CNPJ: $($inputInvoice.'Cnpj Tomador') ..."
                $updatedInvoice = Repair-InvoiceLine -Invoice $inputInvoice -SupplierInfo $supplierInfo
                $updatedInvoices.Add($updatedInvoice)
            }

        }

        if ($OutputFileName -eq $null -or [System.String]::IsNullOrEmpty($OutputFileName)) {
            $_outputDateFormat = Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'
            $_outputFilePath = Join-Path -Path $OutputFileName -ChildPath "NF-Easy-$($_outputDateFormat)-Repaired.xlsx"
            $updatedInvoices | Export-Excel -Path $_outputFilePath -WorksheetName "Data" -NoNumberConversion "*" -AutoSize -ClearSheet
            Write-Host "Exported repaired file to: $($OutputFileName) "
        }
        else {
            # $updatedInvoices | Export-Excel -Path $OutputFileName -WorksheetName "Data" -Numberformat "0,00" -AutoSize -ClearSheet
            $updatedInvoices | Export-Excel -Path $OutputFileName -WorksheetName "Data" -NoNumberConversion "*" -AutoSize -ClearSheet
            Write-Host "Exported repaired file to: $($OutputFileName) "
        }


        Write-host "Repair process completed successfully!"

        return $true;
    }
    catch {
        Write-Error $_
        return $false;
    }
}


function Repair-InvoiceLine {
    param (
        [PSCustomObject]$Invoice,
        [PSCustomObject]$SupplierInfo
    )

    if ($null -eq $Invoice) { throw "$($MyInvocation.MyCommand.Name): Is not possible repair null invoice argument!" }
    if ($null -eq $SupplierInfo) { throw "$($MyInvocation.MyCommand.Name): Is not possible repair invoice with null supplier info argument!" }

    $_logradouro = [System.Text.StringBuilder]::new();

    [void]$_logradouro.Append($SupplierInfo."descricao_tipo_de_logradouro")
    [void]$_logradouro.Append(" ")
    [void]$_logradouro.Append($SupplierInfo."logradouro")

    $_cep = (Repair-Cep -Cep $SupplierInfo."cep") ? (Repair-Cep -Cep $SupplierInfo."cep") : ($SupplierInfo."cep")

    $_bairro = $Invoice."Bairro"
    if ([System.String]::IsNullOrEmpty($_bairro) -or $_bairro.Trim().Length -lt 1) {
        $_bairro = $SupplierInfo."bairro"
    }

    $Invoice."Cep" = $_cep
    $Invoice."Uf Tomador" = $SupplierInfo."Uf"
    $Invoice."Logradouro" = $_logradouro.ToString()
    $Invoice."Cidade" = $SupplierInfo."municipio"
    $Invoice."Numero" = $SupplierInfo."numero"
    # $Invoice."Complemento" = $SupplierInfo."complemento"
    $Invoice."Bairro" = $_bairro
    $Invoice."Telefone" = $SupplierInfo.ddd_telefone_1

    return $Invoice
}