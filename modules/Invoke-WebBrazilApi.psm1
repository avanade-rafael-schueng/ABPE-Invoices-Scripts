function Invoke-BrazilApi {
    param (
        [switch]$Cnpj,
        [string]$Value
    )

    try {
        if ($Cnpj) {
            $uri = Build-BrazilApiUri -Cnpj;
            $uri = [System.Text.StringBuilder]::new($uri.ToString()).Append($value).ToString()
            $response = Invoke-WebRequest -Uri $uri
            if ($response.StatusCode -lt 400)
            {
                return $response.Content;
                
            }
            return $null
        }
    }
    catch {
        Write-Error $_;
        return $null;
    }
    
}

function Build-BrazilApiUri {
    [OutputType([System.UriBuilder])]
    param
    (
        [switch]$Cnpj
    )

    $baseUri = "https://brasilapi.com.br";

    if ($Cnpj) {
        $generatedUri = Get-BrazilApiCNPJUriPath -BaseUri $baseUri -Version 1
        return $generatedUri;
    }
}

function Get-BrazilApiCNPJUriPath {
    [OutputType([System.UriBuilder])]
    param (
        [float]$Version,
        [string]$BaseUri
    )

    try {
        
        $_baseUri = [System.UriBuilder]::new($BaseUri);

        if ($Version -lt 2) {
            $path = "/api/cnpj/v1/"
            $_baseUri.Path = $path;
            return $_baseUri;
        }
    }
    catch {
        Write-Error $_
    }
}