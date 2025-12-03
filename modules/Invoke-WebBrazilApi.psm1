
$IPs = @(
    "http://104.16.38.115",
    "http://45.131.211.227",
    "http://172.67.192.41",
    "http://164.38.155.188",
    "http://172.67.192.12",
    "http://104.17.130.230",
    "http://45.196.29.137",
    "http://181.214.1.44",
    "http://104.17.51.150",
    "http://104.17.79.107",
    "http://184.168.47.39",
    "http://172.67.77.133",
    "http://212.183.88.213",
    "http://104.18.15.139",
    "http://173.245.49.195",
    "http://181.214.1.186",
    "http://185.146.173.12",
    "http://104.18.22.55",
    "http://185.162.230.160",
    "http://104.17.69.10",
    "http://104.18.151.190",
    "http://181.214.1.33",
    "http://104.18.185.118",
    "http://104.17.79.34",
    "http://104.17.32.53",
    "http://104.17.42.186",
    "http://104.19.223.235",
    "http://45.194.53.79",
    "http://173.245.58.96",
    "http://173.245.49.94",
    "http://104.21.207.209",
    "http://104.17.52.44",
    "http://184.168.47.92"
)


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

        if ($Cnpj) {
            $uri = Build-BrazilApiUri -Cnpj;
            $uri = [System.Text.StringBuilder]::new($uri.ToString()).Append($value).ToString()
            $proxyIp = Get-Random -InputObject $ips
            $response = Invoke-WebRequest -Uri $uri -Proxy $proxyIp
            if ($response.StatusCode -lt 400)
            {
                return $response.Content;
                
            }
            return $null
        }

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