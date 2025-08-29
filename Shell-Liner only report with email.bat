@echo off
setlocal

:: ===== Simple header =====
title SANIGEAR TECHNOLOGIES - Report Loader
cls
echo ================================================================
echo   SANIGEAR TECHNOLOGIES
echo   by Jeff Hermo
echo ================================================================
echo.

:: ===== ANSI ESC without using ^ =====
for /F %%A in ('powershell -NoProfile -Command "[char]27"') do set "ESC=%%A"

:: ===== Small firefighter (red only) =====
echo %ESC%[31m            ___
echo           /___\ 
echo          ( o o )     ~~~~~~~
echo           \_-_/     ~~~~~~~~~~
echo          __II__        ~~~~~
echo         /  II  \          ~~~
echo        /___II___\           ~
echo           /  \
echo          /____\%ESC%[0m
echo.

:: ===== Output folder on Desktop =====
set "OUTDIR=%USERPROFILE%\Desktop\Shell only reports"
if not exist "%OUTDIR%" mkdir "%OUTDIR%"

:: ===== Email settings (single email) =====
set "EMAIL_TO="
set "EMAIL_CC="
set "EMAIL_SEND=1"   rem 1 = send now, 0 = open draft

:: ===== Timestamp =====
for /f %%I in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyy-MM-dd_HHmmss')"') do set "TS=%%I"

:: ===== File targets =====
set "OUTCSV1=%OUTDIR%\GearReport_%TS%_ShellOrLiner.csv"
set "OUTCSV2=%OUTDIR%\GearReport_%TS%_Over10Years.csv"
set "OUTXLSX=%OUTDIR%\GearReport_%TS%.xlsx"

:: ===== Service config =====
set "HOST_SCHEME=http"
set "HOST_NAME="
set "HOST_PORT="
set "TOKEN="  rem optional: Bearer token

:: Endpoints
set "API1_PATH=/api/query/GetGearReport"
set "API2_PATH=/api/query/GetItemsOverTenYears"

:: Common query params
set "RECEIVE_STATUS=ACTIVE"

:: =========================
:: 1) Fetch GetGearReport -> CSV1
:: =========================
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $scheme='%HOST_SCHEME%'; $hostname='%HOST_NAME%'; $port=%HOST_PORT%; $path='%API1_PATH%'; $qs=@{ receiveStatus='%RECEIVE_STATUS%' }; $pairs=foreach($k in $qs.Keys){ '{0}={1}' -f [uri]::EscapeDataString($k), [uri]::EscapeDataString([string]$qs[$k]) }; $b=New-Object System.UriBuilder($scheme,$hostname,$port,$path); $b.Query=[string]::Join('&',$pairs); $uri=$b.Uri.AbsoluteUri; Write-Host ('Requesting: ' + $uri); $headers=@{}; $token='%TOKEN%'; if($token -ne ''){ $headers['Authorization']='Bearer ' + $token }; $rows=$null; try { $rows=Invoke-RestMethod -Method GET -Uri $uri -Headers $headers -TimeoutSec 120 } catch { Write-Host 'Remote Server is down, please contact Jeff'; Write-Host ('Error: ' + $_.Exception.Message); if ($_.Exception.Response -and $_.Exception.Response.GetResponseStream) { $sr=New-Object IO.StreamReader $_.Exception.Response.GetResponseStream(); $body=$sr.ReadToEnd(); $sr.Dispose(); Write-Host 'Server response:'; Write-Host $body } }; if($rows -and ($rows.PSObject.Properties.Name -contains 'data')){ $rows=$rows.data }; if(-not $rows){ Write-Host 'No data returned.' } else { $cols='PLANT','CUSTOMER','BATCH_NUMBER','STATION_NUMBER','FIREFIGHTER_NAME','ITEM_TYPE','SERIAL_NUMBER','MANUFACTURER','WAIST','INSEAM','CHEST','SLEEVE','LENGTH','SHELL_LINER'; $rows | Select-Object $cols | Export-Csv -Path '%OUTCSV1%' -NoTypeInformation -Encoding UTF8; Write-Host ('Saved CSV1: ' + '%OUTCSV1%') }"

:: =========================
:: 2) Fetch GetItemsOverTenYears -> CSV2
:: =========================
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $scheme='%HOST_SCHEME%'; $hostname='%HOST_NAME%'; $port=%HOST_PORT%; $path='%API2_PATH%'; $qs=@{ receiveStatus='%RECEIVE_STATUS%' }; $pairs=foreach($k in $qs.Keys){ '{0}={1}' -f [uri]::EscapeDataString($k), [uri]::EscapeDataString([string]$qs[$k]) }; $b=New-Object System.UriBuilder($scheme,$hostname,$port,$path); $b.Query=[string]::Join('&',$pairs); $uri=$b.Uri.AbsoluteUri; Write-Host ('Requesting: ' + $uri); $headers=@{}; $token='%TOKEN%'; if($token -ne ''){ $headers['Authorization']='Bearer ' + $token }; $rows=$null; try { $rows=Invoke-RestMethod -Method GET -Uri $uri -Headers $headers -TimeoutSec 120 } catch { Write-Host 'Remote Server is down, please contact Jeff'; Write-Host ('Error: ' + $_.Exception.Message); if ($_.Exception.Response -and $_.Exception.Response.GetResponseStream) { $sr=New-Object IO.StreamReader $_.Exception.Response.GetResponseStream(); $body=$sr.ReadToEnd(); $sr.Dispose(); Write-Host 'Server response:'; Write-Host $body } }; if($rows -and ($rows.PSObject.Properties.Name -contains 'data')){ $rows=$rows.data }; if(-not $rows){ Write-Host 'No data returned.' } else { $cols='PLANT','CUSTOMER','BATCH_NUMBER','STATION_NUMBER','FIREFIGHTER_NAME','ITEM_TYPE','SERIAL_NUMBER','YEAR','MONTH','MANUFACTURER','WAIST','INSEAM','CHEST','SLEEVE','LENGTH'; $rows | Select-Object $cols | Export-Csv -Path '%OUTCSV2%' -NoTypeInformation -Encoding UTF8; Write-Host ('Saved CSV2: ' + '%OUTCSV2%') }"

:: =========================
:: 3) Build ONE XLSX with TWO TABS, then email ONCE
:: =========================
powershell -NoProfile -ExecutionPolicy Bypass -Command "$csv1='%OUTCSV1%'; $csv2='%OUTCSV2%'; $xlsx='%OUTXLSX%'; try { $xl=New-Object -ComObject Excel.Application; $xl.Visible=$false; $xl.DisplayAlerts=$false; $wb=$xl.Workbooks.Add(); $ws1=$wb.Worksheets.Item(1); $ws1.Name='SHELL OR LINER'; if (Test-Path $csv1) { $wb1=$xl.Workbooks.Open($csv1); $src1=$wb1.Worksheets.Item(1); $src1.UsedRange.Copy($ws1.Range('A1')); $wb1.Close($false); $lc1=$ws1.UsedRange.Columns.Count; $hdr1=$ws1.Range($ws1.Cells.Item(1,1), $ws1.Cells.Item(1,$lc1)); $hdr1.Font.Bold=$true; $hdr1.Interior.Pattern=1; $hdr1.Interior.Color=65535; $ws1.UsedRange.Columns.AutoFit() | Out-Null } else { Write-Host 'CSV1 missing' }; if (Test-Path $csv2) { $ws2=$wb.Worksheets.Add(); $ws2.Name='OVER 10 YEARS OLD'; $wb2=$xl.Workbooks.Open($csv2); $src2=$wb2.Worksheets.Item(1); $src2.UsedRange.Copy($ws2.Range('A1')); $wb2.Close($false); $lc2=$ws2.UsedRange.Columns.Count; $hdr2=$ws2.Range($ws2.Cells.Item(1,1), $ws2.Cells.Item(1,$lc2)); $hdr2.Font.Bold=$true; $hdr2.Interior.Pattern=1; $hdr2.Interior.Color=65535; $ws2.UsedRange.Columns.AutoFit() | Out-Null } else { Write-Host 'CSV2 missing' }; $wb.SaveAs($xlsx,51); $wb.Close($true); $xl.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($ws1) | Out-Null; if ($ws2) { [Runtime.InteropServices.Marshal]::ReleaseComObject($ws2) | Out-Null }; [Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null; [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null; Write-Host ('Saved XLSX: ' + $xlsx) } catch { Write-Host ('Excel step failed: ' + $_.Exception.Message) }"


:: ===== 4) Send ONE email with the combined workbook =====
powershell -NoProfile -ExecutionPolicy Bypass -Command "$xlsx='%OUTXLSX%'; if (Test-Path $xlsx) { try { $ol=New-Object -ComObject Outlook.Application; $mail=$ol.CreateItem(0); $mail.To='%EMAIL_TO%'; if('%EMAIL_CC%' -ne ''){$mail.CC='%EMAIL_CC%'}; $mail.Subject='Gear Reports - Shell/Liner + Over 10 Years'; $mail.Body='Attached is the combined workbook with two tabs: SHELL OR LINER and OVER 10 YEARS OLD.'; $null=$mail.Attachments.Add($xlsx); if('%EMAIL_SEND%' -eq '1'){ $mail.Send(); Write-Host ('Email sent to: %EMAIL_TO%') } else { $mail.Display(); Write-Host ('Email draft opened for: %EMAIL_TO%') } } catch { Write-Host ('Email step failed: ' + $_.Exception.Message) } } else { Write-Host 'Workbook not found; not emailing.' }"

:: ===== 5) Open the XLSX for the user =====
if exist "%OUTXLSX%" start "" "%OUTXLSX%"

echo.
pause
endlocal
