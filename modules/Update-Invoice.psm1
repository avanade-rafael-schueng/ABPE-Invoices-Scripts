function Update-DataInLinesOfInvoice
{
    param (
        [PSCustomObject]$Invoices,
        [String]$PathOfSourceData
    )

    if ($null -eq $Invoices) { throw "$($MyInvocation.MyCommand.Name): Is not possible update data of null invoice argument!" }

    $_source = $PathOfSourceData | ConvertFrom-Json

    foreach ($invoice in $Invoices)
    {
        $_logradouro = [System.Text.StringBuilder]::new();

        [void]$_logradouro.Append($_source."descricao_tipo_de_logradouro")
        [void]$_logradouro.Append(" ")
        [void]$_logradouro.Append($_source."logradouro")

        $invoice."Cep" = $_source."cep"
        $invoice."Uf Tomador" = $_source."Uf"
        $invoice."Logradouro" = $_logradouro.ToString()
        $invoice."Cidade" = $_source."municipio"
        $invoice."Numero" = $_source."numero"
        $invoice."Complemento" = $_source."complemento"
        $invoice."Bairro" = $_source."bairro"
        $invoice."Telefone" = $_source.ddd_telefone_1
    }

    return $Invoices

}