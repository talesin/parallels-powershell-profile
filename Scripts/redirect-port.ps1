$vmIP = (Get-NetIPAddress -AddressFamily IPv4 -InterfaceAlias Ethernet | Select-Object -First 1 -ExpandProperty IPAddress)

netsh interface portproxy reset
netsh interface portproxy add v4tov6 listenaddress=$vmIp listenport=9000 connectaddress=::1 connectport=9000

netstat -ano | findstr :9000