function Connect-AbpeAzure 
{
    ## This makes possible use the MFA to Authenticate with Azure Portal:
    Update-AzConfig -EnableLoginByWam $false | Out-Null

    ##2. Connect to azure
    Connect-AzAccount | Out-Null

    ##3. Set as default subscription to access the AZ portal 
    ## add the possibility to choose another one Subscription Id... You can use the Get-AzContext to find and set...
    Set-AzContext -SubscriptionId "497b54c6-3457-44db-aa0a-42574d938b2d" | Out-Null

    return Get-AzContext;
    
}


