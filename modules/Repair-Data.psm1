function Repair-ManyLinesInInvoice {
    param (
        [PSCustomObject[]]$Lines
    )

    foreach ($line in $Lines) {
        Repair-LineInInvoice -Line $line
    }

    return $Lines
}

function Repair-LineInInvoice {
    param (
        [Object[]]$Line
    )

    try {
        if ($null -ne $Line.'Cep') { $Line.'Cep' = Repair-Cep -Cep $Line.'Cep'; }
        if ($null -ne $Line.'Competencia') { $Line.'Competencia' = Repair-Datetime -DateTime $Line.'Competencia'; }
        if ($null -ne $Line.'ENotasNfeDataAutorizacao') { $Line.'ENotasNfeDataAutorizacao' = Repair-Datetime -DateTime $Line.'ENotasNfeDataAutorizacao'; }
        if ($null -ne $Line.'ENotasNfeDataCancelamento') { $Line.'ENotasNfeDataCancelamento' = Repair-Datetime -DateTime $Line.'ENotasNfeDataCancelamento'; }
    }

    catch {
        Write-Error "Error trying to repair line in invoice: $($_)"
        return $false
    }
    

    return $true
}


function Repair-Cep {
    param(
        [Parameter(Mandatory=$true)]
        [string]$Cep
    )

    $CEP_Limpo = $Cep -replace '\D', ''

    if ($CEP_Limpo.Length -ne 8) {
        Write-Error "O CEP informado '$Cep' não possui 8 dígitos após a limpeza e não pode ser formatado."
        return $null
    }
    
    $CEP_Formatado = $CEP_Limpo -replace '(\d{5})(\d{3})', '$1-$2'
    
    return $CEP_Formatado
}

function Repair-Datetime {
    param 
    (
        $DateTime
    )

    [string]$_datetimeType = $DateTime.GetType().Name.ToLower()

    if ($_datetimeType.Contains("string")) {
        if ([String]::IsNullOrEmpty($_datetimeType)) { return $DateTime }
    }
    
    if ($_datetimeType.Contains("datetime")) {
        return $DateTime.ToString("dd\/MM\/yyyy HH:mm:ss")
    }

    $_datetime = [datetime]::now;

    #TODO: Debug this!
    $_datetimeValue = $DateTime -replace "\s+"

    $isDateTimeConversion = [datetime]::TryParseExact(
        $_datetimeValue,
        "dd/MM/yyyy HH:mm:ss",
        [System.Globalization.CultureInfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::None,
        [ref]$_datetime)

    if ($isDateTimeConversion) {
        $sanitizedDatetime = $_datetime.ToString("dd\/MM\/yyyy HH:mm:ss")
        Write-Host "Trying to sanitizing DateTime from $($DateTime) to $($sanitizedDatetime)";
        return $sanitizedDatetime
    }

    $_date = [System.DateOnly]::FromDateTime([datetime]::Now);

    [System.DateOnly]::TryParseExact(
        $DateTime,
        "dd/MM/yyyy",
        [System.Globalization.CultureInfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::None,
        [ref]$_date)
    
    $sanitizedDatetime = $_date.ToDateTime([TimeOnly]::new(0, 0, 0)).ToString("dd\/MM\/yyyy HH:mm:ss");
    Write-Host "Trying to sanitizing Date from $($DateTime) to $($sanitizedDatetime)";
    return $sanitizedDatetime
    
}
