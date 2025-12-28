$procs = Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -and $_.CommandLine -like "*bot.py*" }
if ($procs) {
    $procs | Select-Object ProcessId,CommandLine
    foreach ($p in $procs) { Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue }
}
Start-Process -FilePath python -ArgumentList '-u bot.py' -WorkingDirectory 'C:\Users\HP\Desktop\Share_bot' -WindowStyle Hidden
