$date = Get-Date

Get-ADUser -filter 'enabled -eq "True"' -Properties * | ForEach-Object {
    $managerDN = $_.Manager
    if ($managerDN) {
        $manager = Get-ADUser -Filter "distinguishedName -eq '$managerDN'" -Properties samaccountname
        $managerSamAccountName = $manager.samaccountname
    } else {
        $managerSamAccountName = $null
    }
    [PSCustomObject]@{
        DisplayName           = $_.DisplayName
        Mail                  = $_.mail
        SamAccountName        = $_.samaccountname
        ExtensionAttribute12  = $_.extensionAttribute12
        Description           = $_.description
        Enabled               = $_.enabled
        Company               = $_.company
        Title                 = $_.title
        Department            = $_.department
        EmployeeNumber        = $_.employeeNumber
        EmployeeID            = $_.employeeid
        LastLogonDate         = $_.LastLogonDate
        Created               = $_.created
        DistinguishedName     = $_.distinguishedName
        ManagerDistinguishedName = $managerDN
        ManagerSamAccountName = $managerSamAccountName
    }
} | Export-CSV -Path "E:\Backup\Gestão de Acessos\Export\Contas Ativas $($date.ToString("dd-MM-yyyy")).csv" -NoTypeInformation -Encoding UTF8 -UseCulture
 