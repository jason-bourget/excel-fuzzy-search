# Grant loopback exemption for Edge WebView so Office Add-ins can reach localhost
CheckNetIsolation LoopbackExempt -a -n="Microsoft.Win32WebViewHost_cw5n1h2txyewy"
Write-Host "Loopback exemption granted successfully." -ForegroundColor Green
pause
