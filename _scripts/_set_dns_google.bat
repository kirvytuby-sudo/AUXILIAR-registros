@echo off
set LOG=C:\2026\CLAUDE\NOMINA LA SANITARIA\_scripts\_dns_log.txt
echo === %DATE% %TIME% === > "%LOG%"
echo Cambiando DNS a Google 8.8.8.8 / 8.8.4.4 ... >> "%LOG%"

powershell -Command "Get-NetAdapter | Where-Object {$_.Status -eq 'Up'} | ForEach-Object { $name = $_.Name; Set-DnsClientServerAddress -InterfaceAlias $name -ServerAddresses ('8.8.8.8','8.8.4.4'); Write-Output \"DNS cambiado en: $name\" }" >> "%LOG%" 2>&1

echo. >> "%LOG%"
echo Verificando DNS actual: >> "%LOG%"
powershell -Command "Get-DnsClientServerAddress -AddressFamily IPv4 | Where-Object {$_.ServerAddresses} | Select-Object InterfaceAlias, ServerAddresses | Format-Table -AutoSize" >> "%LOG%" 2>&1

echo. >> "%LOG%"
echo Limpiando cache DNS... >> "%LOG%"
ipconfig /flushdns >> "%LOG%" 2>&1

echo === FIN === >> "%LOG%"
