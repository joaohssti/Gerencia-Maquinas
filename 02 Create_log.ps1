function Get-ComputerInfo {
    # Informações básicas
    $computerInfo = @{
        data = Get-Date -Format "yyyy/MM/dd HH:mm"
        Nome = $env:COMPUTERNAME
        User = ([adsisearcher]"(samaccountname=$env:USERNAME)").FindOne().Properties['displayname']
        cpf = $env:USERNAME
    }
    
    # Não remova o MAC pois é usado como índice na planilha posteriormente
    # Rede (MAC ETH, MAC WIFI e IP)
    $ethernet = Get-NetAdapter | Where-Object { $_.Name -like "*Ethernet*" } | Select-Object -First 1
    $wifi = Get-NetAdapter | Where-Object { $_.Name -like "*Wi-Fi*" } | Select-Object -First 1
    
    $computerInfo.MAC = $ethernet.MacAddress
    $computerInfo.MAC_WiFi = if ($wifi) { $wifi.MacAddress } else { "NP" }
    $computerInfo.IP = (Get-NetIPAddress | Where-Object { 
        $_.AddressFamily -eq "IPv4" -and $_.InterfaceAlias -match "Ethernet|Wi-Fi" }).IPAddress

    # Outlook
    $outlookPath = "$env:USERPROFILE\Documents\Arquivos do Outlook"
    $computerInfo.outlook = if (Test-Path $outlookPath) { 
        (Get-ChildItem $outlookPath -File | Where-Object { 
            $_.Extension -match "\.pst|\.ost" }).BaseName -join ", " 
    } else { "NP" }

    # Tempo de inicialização (tempo dos primeiros eventos do windows até o login)
    $computerInfo.Inicializacao = [math]::Round(((Get-Date) - (Get-EventLog -LogName 'System' -InstanceId 1 | 
        Select-Object -First 1).TimeGenerated).TotalSeconds/60, 2)

    $computerInfo.OS = (Get-WmiObject Win32_OperatingSystem).Caption

    # Volumes (IGNORA APENAS UNIDADES DO SERVIDOR ESPECÍFICO)
    # Se você possui um servior e não quer que suas unidades sejam listadas coloque o nome em "\\server*"
    $computerInfo.Volume = Get-WmiObject Win32_LogicalDisk | Where-Object { $_.DriveType -ne 4 -or $_.ProviderName -notlike "\\server*" } | ForEach-Object {
        $usage = if ($_.Size -gt 0) { [math]::Round(($_.Size - $_.FreeSpace)/$_.Size*100, 2) } else { 0 }
        "$($_.DeviceID) - $([math]::Round($_.Size/1GB, 2)) GB - Uso: $usage%"
    }

    $computerInfo.Disco = Get-PhysicalDisk | Select-Object FriendlyName, MediaType | ForEach-Object { "$($_.FriendlyName) - $($_.MediaType)"}

    $computerInfo.Processador = (Get-WmiObject Win32_Processor).Name

    # Memória (módulos separadamente)
    $memoryModules = Get-WmiObject Win32_PhysicalMemory
    $computerInfo.Memoria = @()
    foreach ($module in $memoryModules) {
        $computerInfo.Memoria += "$([math]::Round($module.Capacity/1GB, 2)) GB - $($module.Speed) MHz"
    }
    $computerInfo.Memoria = $computerInfo.Memoria -join " + "
    
    # Monitores com tipo de conexão
    $monitorIDs = Get-WmiObject WmiMonitorID -Namespace root\wmi
    $monitorConnections = Get-WmiObject -Namespace root\wmi -Class WmiMonitorConnectionParams
    
    $computerInfo.Monitor = @()
    for ($i = 0; $i -lt $monitorIDs.Count; $i++) {
        $manufacturer = ([System.Text.Encoding]::ASCII.GetString($monitorIDs[$i].ManufacturerName) -replace '\0','').Trim()
        $model = ([System.Text.Encoding]::ASCII.GetString($monitorIDs[$i].UserFriendlyName) -replace '\0','').Trim()
        
        $connectionType = if ($i -lt $monitorConnections.Count) {
            switch ($monitorConnections[$i].VideoOutputTechnology) {
                0 { "VGA" }
                1 { "SVGA" }
                2 { "Composite" }
                3 { "Component" }
                4 { "DVI" }
                5 { "HDMI" }
                6 { "LVDS" }
                7 { "DisplayPort" }
                default { "Unknown" }
            }
        } else {
            "Unknown"
        }
        
        $computerInfo.Monitor += "$manufacturer-$model ($connectionType)"
    }

    return $computerInfo
}

# CAMINHO DA PASTA DE LOGS NO SERVIDOR
$logDirectory = "\\server\..."

# Teste
$logDirectory = "C:\Users\Desktop\00 Testing"

$computerData = Get-ComputerInfo
$logPath = "$($logDirectory)\$($computerData.MAC).json"

$computerData | ConvertTo-Json -Depth 5 | Out-File -FilePath $logPath -Encoding utf8