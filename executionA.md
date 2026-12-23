# 本機 Python 套件盤點與報告製作 — 完整執行指令與結果紀錄 (`executionA.md`)

> **執行環境資訊**
> - **作業系統**：Windows（Windows PowerShell 5.1）
> - **工作目錄**：`C:\Users\KSUEDU`
> - **執行日期**：`2026-12-23`（台灣時間 UTC+8）
> - **指令總數**：`22` 道 PowerShell 指令（含環境探索、套件解析、除錯修正與檔案驗證）
> - **對應套件清單**：`MyPythonPackages.md`

## 執行總覽索引

| # | 執行時間 (UTC+8) | 階段 | 指令摘要 | Exit Code |
| ---: | --- | --- | --- | :---: |
| 1 | `2026-12-23 19:33:57` | 階段一：環境探索 | 探索 py 啟動器、PATH、登錄檔與常見 Python/工具目錄 | `1` |
| 2 | `2026-12-23 19:34:10` | 階段一：環境探索 | 檢查 Programs\Python、根目錄、UserProfile 深度 3 venv 與 WindowsApps | `0` |
| 3 | `2026-12-23 19:34:18` | 階段一：環境探索 | 檢查磁碟機、usersite、桌面/文件/下載資料夾與 pyvenv.cfg | `0` |
| 4 | `2026-12-23 19:34:30` | 階段一：環境探索 | 掃描 D:\ 根目錄與 Program Files 下的 python.exe / pyvenv.cfg | `1` |
| 5 | `2026-12-23 19:34:37` | 階段一：環境探索 | 以完整路徑重新列出 D:\ 與 Program Files 之 Python 環境 | `0` |
| 6 | `2026-12-23 19:35:12` | 階段二：套件收集 | 對 5 個 Python 環境執行 collect_packages.py 收集套件 JSON | `0` |
| 7 | `2026-12-23 19:35:24` | 階段二：套件收集 | 檢視收集到的套件統計、multi_loc/multi_exe 與未認領腳本 | `0` |
| 8 | `2026-12-23 19:35:40` | 階段二：套件收集 | 檢查 torchvision、LibreOffice site-packages 與雙 FastAPI venv 差異 | `0` |
| 9 | `2026-12-23 19:35:47` | 階段二：套件收集 | 比對 d_venv / fastapi_venv 版本差異並讀取 numba / pygrun 檔頭 | `0` |
| 10 | `2026-12-23 19:36:20` | 階段二：套件收集 | 執行 generate_report.py 產生 MyPythonPackages.md | `0` |
| 11 | `2026-12-23 19:40:03` | 階段三：agy 與備份 | 檢查 D:\agy 目錄內容與 Python 環境 | `0` |
| 12 | `2026-12-23 19:40:34` | 階段三：agy 與備份 | 確認 D:\agy 為空目錄並全碟遞迴搜尋 D:\ | `1` |
| 13 | `2026-12-23 19:41:20` | 階段三：agy 與備份 | 定位 agy.exe 執行檔與設定資料夾 | `0` |
| 14 | `2026-12-23 19:42:17` | 階段三：agy 與備份 | 將 MyPythonPackages.md 複製到 D:\agy\ | `0` |
| 15 | `2026-12-23 19:44:53` | 階段四：圖表與 PPTX | 檢視 D:\A130E113的報告 與偵測 PPTX/繪圖/Office 工具 | `0` |
| 16 | `2026-12-23 19:45:05` | 階段四：圖表與 PPTX | 確認 matplotlib 可用的繁體中文字型（Microsoft JhengHei） | `0` |
| 17 | `2026-12-23 19:45:53` | 階段四：圖表與 PPTX | 執行 dump_envs.py 與 make_charts.py 產生 JSON 與兩張圖表 | `0` |
| 18 | `2026-12-23 19:47:06` | 階段四：圖表與 PPTX | 第 1 次執行 build_pptx.py（遭遇 raw string 尾端反斜線 SyntaxError） | `1` |
| 19 | `2026-12-23 19:47:35` | 階段四：圖表與 PPTX | 第 2 次執行 build_pptx.py（遭遇 table Cell WordWrap COM 例外） | `1` |
| 20 | `2026-12-23 19:48:11` | 階段四：圖表與 PPTX | 第 3 次執行 build_pptx.py（成功產生 12 頁 PPTX 與 12 張 PNG） | `0` |
| 21 | `2026-12-23 19:50:24` | 階段四：圖表與 PPTX | 修正 6 處排版細節後重新產生 12 頁 PPTX 與 PNG 縮圖 | `0` |
| 22 | `2026-12-23 19:53:23` | 階段四：圖表與 PPTX | 驗證 MyPythonPackages.pptx 與兩份 MyPythonPackages.md 檔案大小 | `0` |

> **非零 Exit Code 說明**
> - **指令 #1**：`py -0p` 將標題訊息輸出至 stderr，導致 PowerShell 原生命令包裝顯示 `NativeCommandError`（Exit Code `1`），但實際偵測結果完整。
> - **指令 #4、#12**：遞迴掃描 `D:\` 與 `C:\Program Files` 時遇到受保護系統資料夾（如 `System Volume Information`）無法存取而回傳 `1`，其餘環境皆已完整列出。
> - **指令 #18、#19**：執行 `build_pptx.py` 時實際遇到的 `SyntaxError` 與 PowerPoint COM `WordWrap` 例外，均於後續步驟修正並於指令 #20、#21 成功完成。

---

## 階段一：環境探索與 Python 安裝盤點

### 指令 #1：探索 py 啟動器、PATH、登錄檔與常見 Python/工具目錄

- **工具摘要**：`Discover Python installations`
- **執行時間**：`2026-12-23 19:33:57` (UTC+8)
- **Exit Code**：`1`

**執行指令（PowerShell）**

```powershell
Write-Host "=== py -0p ==="
if (Get-Command py -ErrorAction SilentlyContinue) { py -0p 2>&1 } else { Write-Host "py launcher not found" }

Write-Host "`n=== where python ==="
Get-Command python, python3, pip, pip3, conda, mamba, uv, pipx -All -ErrorAction SilentlyContinue | Select-Object Name, Source | Format-Table -AutoSize

Write-Host "`n=== Registry Python installs ==="
$regPaths = @(
    "HKCU:\Software\Python\PythonCore",
    "HKLM:\Software\Python\PythonCore",
    "HKLM:\Software\WOW6432Node\Python\PythonCore"
)
foreach ($rp in $regPaths) {
    if (Test-Path $rp) {
        Get-ChildItem $rp | ForEach-Object {
            $ip = Join-Path $_.PSPath "InstallPath"
            if (Test-Path $ip) {
                $props = Get-ItemProperty $ip
                Write-Host "$rp -> $($_.PSChildName): $($props.'(default)') | Exe: $($props.ExecutablePath)"
            }
        }
    }
}

Write-Host "`n=== Common Python/Env directories ==="
$candidates = @(
    "$env:LOCALAPPDATA\Programs\Python",
    "$env:ProgramFiles\Python*",
    "${env:ProgramFiles(x86)}\Python*",
    "C:\Python*",
    "$env:USERPROFILE\anaconda3",
    "$env:USERPROFILE\miniconda3",
    "$env:USERPROFILE\miniforge3",
    "$env:USERPROFILE\mambaforge",
    "C:\ProgramData\anaconda3",
    "C:\ProgramData\miniconda3",
    "$env:USERPROFILE\.conda",
    "$env:USERPROFILE\.local\bin",
    "$env:USERPROFILE\.local\pipx",
    "$env:APPDATA\uv\tools",
    "$env:LOCALAPPDATA\uv",
    "$env:APPDATA\Python",
    "$env:USERPROFILE\AppData\Local\Microsoft\WindowsApps\python*.exe",
    "$env:USERPROFILE\.pyenv",
    "$env:USERPROFILE\scoop\apps\python*",
    "$env:USERPROFILE\scoop\apps\miniconda*",
    "$env:USERPROFILE\scoop\apps\anaconda*"
)
foreach ($c in $candidates) {
    $resolved = Get-Item $c -ErrorAction SilentlyContinue
    if ($resolved) {
        foreach ($item in $resolved) {
            Write-Host "Found: $($item.FullName)"
        }
    }
}
```

**執行結果**

```text
Created At: 2026-12-23T19:34:04+08:00
Completed At: 2026-12-23T19:34:10+08:00
Command exited with code 1.

Command output:
=== py -0p ===

 -3.10-64       C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exepy : Installed Pythons found by C:\WINDOWS\py.exe Launcher for Windows *
At line:2 char:53
+ ...  (Get-Command py -ErrorAction SilentlyContinue) { py -0p 2>&1 } else  ...
+                                                       ~~~~~~~~~~~
    + CategoryInfo          : NotSpecified: (Installed Pytho...r for Windows *:String) [], RemoteException
    + FullyQualifiedErrorId : NativeCommandError
 

=== where python ===

Name        Source                                                                  
----        ------                                                                  
python.exe  C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe      
python.exe  C:\Users\KSUEDU\AppData\Local\Microsoft\WindowsApps\python.exe          
python3.exe C:\Users\KSUEDU\AppData\Local\Microsoft\WindowsApps\python3.exe         
pip.exe     C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts\pip.exe 
pip3.exe    C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts\pip3.exe



=== Registry Python installs ===
HKCU:\Software\Python\PythonCore -> 3.10: C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\ | Exe: C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe

=== Common Python/Env directories ===
Found: C:\Users\KSUEDU\AppData\Local\Programs\Python
Found: C:\Users\KSUEDU\AppData\Local\Microsoft\WindowsApps\python.exe
Found: C:\Users\KSUEDU\AppData\Local\Microsoft\WindowsApps\python3.exe
```

### 指令 #2：檢查 Programs\Python、根目錄、UserProfile 深度 3 venv 與 WindowsApps

- **工具摘要**：`Check for other Python envs`
- **執行時間**：`2026-12-23 19:34:10` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
Write-Host "=== Programs\Python ==="
Get-ChildItem "$env:LOCALAPPDATA\Programs\Python" -Force -ErrorAction SilentlyContinue | Select-Object Name, FullName

Write-Host "`n=== C:\ root ==="
Get-ChildItem "C:\" -Directory -Force -ErrorAction SilentlyContinue | Select-Object Name

Write-Host "`n=== User profile top-level ==="
Get-ChildItem "$env:USERPROFILE" -Directory -Force -ErrorAction SilentlyContinue | Select-Object Name

Write-Host "`n=== Check for venvs (pyvenv.cfg) in UserProfile (depth 3) ==="
Get-ChildItem "$env:USERPROFILE" -Filter "pyvenv.cfg" -Depth 3 -Force -ErrorAction SilentlyContinue | Select-Object FullName

Write-Host "`n=== Check Scripts & site-packages of Python310 ==="
$py = "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe"
& $py --version
& $py -c "import sys, site; print('sys.executable:', sys.executable); print('sys.prefix:', sys.prefix); print('sys.path:', sys.path); print('sitepackages:', site.getsitepackages()); print('usersite:', site.getusersitepackages())"

Write-Host "`n=== Check WindowsApps python ==="
$wa = Get-Item "$env:USERPROFILE\AppData\Local\Microsoft\WindowsApps\python*.exe" -ErrorAction SilentlyContinue
$wa | Select-Object FullName, Length, LinkType, Target | Format-Table -AutoSize
```

**執行結果**

```text
Created At: 2026-12-23T19:34:14+08:00
Completed At: 2026-12-23T19:34:18+08:00
Command exited with code 0.

Command output:
=== Programs\Python ===


=== C:\ root ===

=== User profile top-level ===

=== Check for venvs (pyvenv.cfg) in UserProfile (depth 3) ===

=== Check Scripts & site-packages of Python310 ===
Python 3.10.6
sys.executable: C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe
sys.prefix: C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310
sys.path: ['', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\python310.zip', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\DLLs', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\lib', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\lib\\site-packages', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\lib\\site-packages\\win32', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\lib\\site-packages\\win32\\lib', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\lib\\site-packages\\Pythonwin']
sitepackages: ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\lib\\site-packages']
usersite: C:\Users\KSUEDU\AppData\Roaming\Python\Python310\site-packages

=== Check WindowsApps python ===
Name                      FullName                                                      
----                      --------                                                      
Python310                 C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310       
$Recycle.Bin                                                                            
Documents and Settings                                                                  
PerfLogs                                                                                
Program Files                                                                           
Program Files (x86)                                                                     
ProgramData                                                                             
Recovery                                                                                
System Volume Information                                                               
Users                                                                                   
Windows                                                                                 
.cache                                                                                  
.gemini                                                                                 
.matplotlib                                                                             
.VirtualBox                                                                             
AppData                                                                                 
Application Data                                                                        
Contacts                                                                                
Cookies                                                                                 
Desktop                                                                                 
Documents                                                                               
Downloads                                                                               
Favorites                                                                               
Links                                                                                   
Local Settings                                                                          
Music                                                                                   
My Documents                                                                            
NetHood                                                                                 
OneDrive                                                                                
Pictures                                                                                
PrintHood                                                                               
Recent                                                                                  
Saved Games                                                                             
Searches                                                                                
SendTo                                                                                  
Start Menu                                                                              
Templates                                                                               
Videos                                                                                  
VirtualBox VMs                                                                          
                          C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\pyvenv.cfg



FullName                                                        Length LinkType Target
--------                                                        ------ -------- ------
C:\Users\KSUEDU\AppData\Local\Microsoft\WindowsApps\python.exe       0          {}    
C:\Users\KSUEDU\AppData\Local\Microsoft\WindowsApps\python3.exe      0          {}    
```

### 指令 #3：檢查磁碟機、usersite、桌面/文件/下載資料夾與 pyvenv.cfg

- **工具摘要**：`Check drives, venv, and folders`
- **執行時間**：`2026-12-23 19:34:18` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
Write-Host "=== Drives ==="
Get-PSDrive -PSProvider FileSystem | Select-Object Name, Root, Used, Free | Format-Table -AutoSize

Write-Host "=== Check usersite ==="
Test-Path "C:\Users\KSUEDU\AppData\Roaming\Python\Python310\site-packages"

Write-Host "=== Check Desktop/Documents/Downloads folders ==="
Get-ChildItem "$env:USERPROFILE\Desktop", "$env:USERPROFILE\Documents", "$env:USERPROFILE\Downloads" -Directory -Force -ErrorAction SilentlyContinue | Select-Object FullName

Write-Host "=== Check venv pyvenv.cfg ==="
Get-Content "C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\pyvenv.cfg"

Write-Host "=== Check Programs ==="
Get-ChildItem "$env:LOCALAPPDATA\Programs" -Directory -Force -ErrorAction SilentlyContinue | Select-Object Name, FullName
```

**執行結果**

```text
Created At: 2026-12-23T19:34:23+08:00
Completed At: 2026-12-23T19:34:30+08:00
Command exited with code 0.

Command output:
=== Drives ===

Name Root        Used         Free
---- ----        ----         ----
C    C:\  95491198976 925697392640
D    D:\  45779398656 952276205568
H    H:\            0             


=== Check usersite ===
False
=== Check Desktop/Documents/Downloads folders ===

=== Check venv pyvenv.cfg ===
=== Check Programs ===
FullName                                      
--------                                      
C:\Users\KSUEDU\Desktop\stable-diffusion-webui
C:\Users\KSUEDU\Documents\My Music            
C:\Users\KSUEDU\Documents\My Pictures         
C:\Users\KSUEDU\Documents\My Videos           
C:\Users\KSUEDU\Documents\自訂 Office 範本        
home = C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310
include-system-site-packages = false
version = 3.10.6
C:\Users\KSUEDU\AppData\Local\Programs\Common 
C:\Users\KSUEDU\AppData\Local\Programs\Python 
```

### 指令 #4：掃描 D:\ 根目錄與 Program Files 下的 python.exe / pyvenv.cfg

- **工具摘要**：`Check D drive and Program Files`
- **執行時間**：`2026-12-23 19:34:30` (UTC+8)
- **Exit Code**：`1`

**執行指令（PowerShell）**

```powershell
Write-Host "=== D:\ root ==="
Get-ChildItem "D:\" -Force -ErrorAction SilentlyContinue | Select-Object Name

Write-Host "`n=== Search D:\ for pyvenv.cfg or python.exe (depth 3) ==="
Get-ChildItem "D:\" -Filter "python.exe" -Depth 3 -Force -ErrorAction SilentlyContinue | Select-Object FullName
Get-ChildItem "D:\" -Filter "pyvenv.cfg" -Depth 3 -Force -ErrorAction SilentlyContinue | Select-Object FullName

Write-Host "`n=== Search C:\Program Files for python.exe (depth 3) ==="
Get-ChildItem "C:\Program Files", "C:\Program Files (x86)" -Filter "python.exe" -Depth 3 -Force -ErrorAction SilentlyContinue | Select-Object FullName
```

**執行結果**

```text
Created At: 2026-12-23T19:34:32+08:00
Completed At: 2026-12-23T19:34:37+08:00
Command exited with code 1.

Command output:
=== D:\ root ===


=== Search D:\ for pyvenv.cfg or python.exe (depth 3) ===
Name                                 
----                                 
$MfeDeepRem                          
$RECYCLE.BIN                         
.venv                                
A130E113                             
A130E113的報告                          
agy                                  
Config.Msi                           
G140A002                             
G140A002_20260428                    
G140A002_MemProcFS                   
kali-linux-2025.4-virtualbox-amd64   
myFirstFastapi                       
Notepad++                            
Recovery                             
System Volume Information            
XAMPP                                
kali-linux-2025.4-virtualbox-amd64.7z
memdump.mem                          
機器學習 A130E113.pptx                   
                                     
                                     
                                     
                                     

=== Search C:\Program Files for python.exe (depth 3) ===
                                     
```

### 指令 #5：以完整路徑重新列出 D:\ 與 Program Files 之 Python 環境

- **工具摘要**：`List all Python envs on D and C`
- **執行時間**：`2026-12-23 19:34:37` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
Write-Host "=== D:\ python.exe (depth 4) ==="
Get-ChildItem "D:\" -Filter "python.exe" -Depth 4 -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }

Write-Host "`n=== D:\ pyvenv.cfg (depth 4) ==="
Get-ChildItem "D:\" -Filter "pyvenv.cfg" -Depth 4 -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }

Write-Host "`n=== C:\Program Files python.exe (depth 3) ==="
Get-ChildItem "C:\Program Files", "C:\Program Files (x86)" -Filter "python.exe" -Depth 3 -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }

Write-Host "`n=== Check D:\.venv pyvenv.cfg ==="
if (Test-Path "D:\.venv\pyvenv.cfg") { Get-Content "D:\.venv\pyvenv.cfg" }

Write-Host "`n=== Check D:\myFirstFastapi contents ==="
Get-ChildItem "D:\myFirstFastapi" -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }
```

**執行結果**

```text
Created At: 2026-12-23T19:34:40+08:00
Completed At: 2026-12-23T19:34:51+08:00
Command exited with code 0.

Command output:
=== D:\ python.exe (depth 4) ===
D:\.venv\Scripts\python.exe
D:\myFirstFastapi\.venv\Scripts\python.exe

=== D:\ pyvenv.cfg (depth 4) ===
D:\.venv\pyvenv.cfg
D:\myFirstFastapi\.venv\pyvenv.cfg

=== C:\Program Files python.exe (depth 3) ===
C:\Program Files\LibreOffice\program\python.exe

=== Check D:\.venv pyvenv.cfg ===
home = C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310
include-system-site-packages = false
version = 3.10.6

=== Check D:\myFirstFastapi contents ===
D:\myFirstFastapi\.venv
D:\myFirstFastapi\__pycache__
D:\myFirstFastapi\main.py
D:\myFirstFastapi\router_example.py
```

---

## 階段二：套件收集、資料檢驗與 MyPythonPackages.md 產出

### 指令 #6：對 5 個 Python 環境執行 collect_packages.py 收集套件 JSON

- **工具摘要**：`Collect packages from all Python envs`
- **執行時間**：`2026-12-23 19:35:12` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
$scratch = "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch"
$collector = "$scratch\collect_packages.py"

$envs = @(
    @{ Id = "system_py310"; Label = "系統/使用者 Python 3.10"; Exe = "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe" },
    @{ Id = "sd_webui_venv"; Label = "Stable Diffusion WebUI 虛擬環境"; Exe = "C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\python.exe" },
    @{ Id = "d_venv"; Label = "D:\.venv 虛擬環境"; Exe = "D:\.venv\Scripts\python.exe" },
    @{ Id = "fastapi_venv"; Label = "D:\myFirstFastapi\.venv 虛擬環境"; Exe = "D:\myFirstFastapi\.venv\Scripts\python.exe" },
    @{ Id = "libreoffice_py"; Label = "LibreOffice 內建 Python"; Exe = "C:\Program Files\LibreOffice\program\python.exe" }
)

$env:PYTHONIOENCODING = "utf-8"

foreach ($e in $envs) {
    $out = "$scratch\$($e.Id).json"
    Write-Host "Collecting $($e.Id): $($e.Exe)"
    if (Test-Path $e.Exe) {
        $ver = & $e.Exe --version 2>&1
        Write-Host "  Version: $ver"
        & $e.Exe $collector | Out-File -FilePath $out -Encoding utf8
        if ($LASTEXITCODE -eq 0) {
            $data = Get-Content $out -Raw -Encoding utf8 | ConvertFrom-Json
            Write-Host "  Packages: $($data.package_count), Unclaimed scripts: $($data.unclaimed_scripts.Count)"
        } else {
            Write-Host "  FAILED with exit code $LASTEXITCODE"
        }
    } else {
        Write-Host "  NOT FOUND"
    }
}
```

**執行結果**

```text
Created At: 2026-12-23T19:35:16+08:00
Completed At: 2026-12-23T19:35:24+08:00
Command exited with code 0.

Command output:
Collecting system_py310: C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe
  Version: Python 3.10.6
  Packages: 6, Unclaimed scripts: 2
Collecting sd_webui_venv: C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\python.exe
  Version: Python 3.10.6
  Packages: 120, Unclaimed scripts: 8
Collecting d_venv: D:\.venv\Scripts\python.exe
  Version: Python 3.10.6
  Packages: 17, Unclaimed scripts: 6
Collecting fastapi_venv: D:\myFirstFastapi\.venv\Scripts\python.exe
  Version: Python 3.10.6
  Packages: 17, Unclaimed scripts: 6
Collecting libreoffice_py: C:\Program Files\LibreOffice\program\python.exe
  Version: Python 3.10.19
  Packages: 0, Unclaimed scripts: 0
```

### 指令 #7：檢視收集到的套件統計、multi_loc/multi_exe 與未認領腳本

- **工具摘要**：`Inspect collected package JSON data`
- **執行時間**：`2026-12-23 19:35:24` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
$py = "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe"
$scratch = "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch"
& $py -c @"
import json, pathlib
scratch = pathlib.Path(r'$scratch')
for name in ['system_py310', 'sd_webui_venv', 'd_venv', 'fastapi_venv', 'libreoffice_py']:
    p = scratch / f'{name}.json'
    d = json.loads(p.read_text(encoding='utf-8-sig'))
    print(f'=== {name} ({d[\"package_count\"]} pkgs) ===')
    print('  scripts_dir:', d['scripts_dir'])
    print('  site_packages:', d['site_packages'])
    print('  unclaimed:', [pathlib.Path(x).name for x in d['unclaimed_scripts']])
    multi_loc = [(x['name'], len(x['locations'])) for x in d['packages'] if len(x['locations']) > 3]
    if multi_loc:
        print('  multi_loc (>3):', multi_loc)
    multi_exe = [(x['name'], len(x['executables'])) for x in d['packages'] if len(x['executables']) > 5]
    if multi_exe:
        print('  multi_exe (>5):', multi_exe)
    exe_pkgs = [(x['name'], x['executables']) for x in d['packages'] if x['executables']]
    print(f'  pkgs with exes: {len(exe_pkgs)}')
    if name == 'system_py310':
        for x in d['packages']:
            print('   ', x['name'], x['version'], '->', x['locations'], '| exes:', x['executables'])
    elif name == 'sd_webui_venv':
        for n, es in exe_pkgs:
            print(f'    exe: {n} -> {[pathlib.Path(e).name for e in es]}')
"@
```

**執行結果**

```text
Created At: 2026-12-23T19:35:35+08:00
Completed At: 2026-12-23T19:35:40+08:00
Command exited with code 0.

Command output:
=== system_py310 (6 pkgs) ===
  scripts_dir: C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts
  site_packages: ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\lib\\site-packages']
  unclaimed: ['pywin32_postinstall.py', 'pywin32_testall.py']
  multi_loc (>3): [('pywin32', 9)]
  multi_exe (>5): [('pip', 9), ('setuptools', 8)]
  pkgs with exes: 5
    colorama 0.4.6 -> ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\colorama'] | exes: []
    docx2pdf 0.1.8 -> ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\docx2pdf'] | exes: ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Scripts\\docx2pdf.exe']
    pip 22.2.1 -> ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pip'] | exes: ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pip\\_vendor\\distlib\\t32.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pip\\_vendor\\distlib\\t64-arm.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pip\\_vendor\\distlib\\t64.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pip\\_vendor\\distlib\\w32.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pip\\_vendor\\distlib\\w64-arm.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pip\\_vendor\\distlib\\w64.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Scripts\\pip.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Scripts\\pip3.10.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Scripts\\pip3.exe']
    pywin32 308 -> ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\adodbapi', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\isapi', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pythoncom.py', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pythonwin', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pywin32.version.txt', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pywin32_system32', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\win32', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\win32com', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\win32comext'] | exes: ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pythonwin\\Pythonwin.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\win32\\pythonservice.exe']
    setuptools 63.2.0 -> ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\_distutils_hack', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\pkg_resources', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\setuptools'] | exes: ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\setuptools\\cli-32.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\setuptools\\cli-64.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\setuptools\\cli-arm64.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\setuptools\\cli.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\setuptools\\gui-32.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\setuptools\\gui-64.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\setuptools\\gui-arm64.exe', 'C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\setuptools\\gui.exe']
    tqdm 4.67.0 -> ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Lib\\site-packages\\tqdm'] | exes: ['C:\\Users\\KSUEDU\\AppData\\Local\\Programs\\Python\\Python310\\Scripts\\tqdm.exe']
=== sd_webui_venv (120 pkgs) ===
  scripts_dir: C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts
  site_packages: ['C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\lib\\site-packages']
  unclaimed: ['activate', 'activate.bat', 'Activate.ps1', 'deactivate.bat', 'numba', 'pygrun', 'python.exe', 'pythonw.exe']
  multi_loc (>3): [('matplotlib', 4), ('torch', 4), ('torchvision', 199)]
  multi_exe (>5): [('pip', 9), ('setuptools', 8)]
  pkgs with exes: 18
    exe: accelerate -> ['accelerate-config.exe', 'accelerate-launch.exe', 'accelerate.exe']
    exe: charset-normalizer -> ['normalizer.exe']
    exe: fonttools -> ['fonttools.exe', 'pyftmerge.exe', 'pyftsubset.exe', 'ttx.exe']
    exe: ftfy -> ['ftfy.exe']
    exe: gradio -> ['gradio.exe', 'upload_theme.exe']
    exe: httpx -> ['httpx.exe']
    exe: huggingface-hub -> ['huggingface-cli.exe']
    exe: imageio -> ['imageio_download_bin.exe', 'imageio_remove_bin.exe']
    exe: jsonschema -> ['jsonschema.exe']
    exe: numpy -> ['f2py.exe']
    exe: pip -> ['t32.exe', 't64-arm.exe', 't64.exe', 'w32.exe', 'w64-arm.exe', 'w64.exe', 'pip.exe', 'pip3.10.exe', 'pip3.exe']
    exe: setuptools -> ['cli-32.exe', 'cli-64.exe', 'cli-arm64.exe', 'cli.exe', 'gui-32.exe', 'gui-64.exe', 'gui-arm64.exe', 'gui.exe']
    exe: sympy -> ['isympy.exe']
    exe: tifffile -> ['lsm2bin.exe', 'tiff2fsspec.exe', 'tiffcomment.exe', 'tifffile.exe']
    exe: torch -> ['nvfuser_tests.exe', 'protoc.exe', 'convert-caffe2-to-onnx.exe', 'convert-onnx-to-caffe2.exe', 'torchrun.exe']
    exe: tqdm -> ['tqdm.exe']
    exe: transformers -> ['transformers-cli.exe']
    exe: uvicorn -> ['uvicorn.exe']
=== d_venv (17 pkgs) ===
  scripts_dir: D:\.venv\Scripts
  site_packages: ['D:\\.venv', 'D:\\.venv\\lib\\site-packages']
  unclaimed: ['activate', 'activate.bat', 'Activate.ps1', 'deactivate.bat', 'python.exe', 'pythonw.exe']
  multi_exe (>5): [('pip', 9), ('setuptools', 8)]
  pkgs with exes: 5
=== fastapi_venv (17 pkgs) ===
  scripts_dir: D:\myFirstFastapi\.venv\Scripts
  site_packages: ['D:\\myFirstFastapi\\.venv', 'D:\\myFirstFastapi\\.venv\\lib\\site-packages']
  unclaimed: ['activate', 'activate.bat', 'Activate.ps1', 'deactivate.bat', 'python.exe', 'pythonw.exe']
  multi_exe (>5): [('pip', 9), ('setuptools', 8)]
  pkgs with exes: 5
=== libreoffice_py (0 pkgs) ===
  scripts_dir: None
  site_packages: ['C:\\Program Files\\LibreOffice\\program\\python-core-3.10.19', 'C:\\Program Files\\LibreOffice\\program\\python-core-3.10.19\\lib\\site-packages']
  unclaimed: []
  pkgs with exes: 0
```

### 指令 #8：檢查 torchvision、LibreOffice site-packages 與雙 FastAPI venv 差異

- **工具摘要**：`Inspect torchvision, LibreOffice, and venvs`
- **執行時間**：`2026-12-23 19:35:40` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
$py = "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe"
$scratch = "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch"
& $py -c @"
import json, pathlib
scratch = pathlib.Path(r'$scratch')

sd = json.loads((scratch / 'sd_webui_venv.json').read_text(encoding='utf-8-sig'))
for x in sd['packages']:
    if x['name'].lower() in ('torchvision', 'torch', 'matplotlib', 'numba', 'antlr4-python3-runtime'):
        print(x['name'], x['version'], 'locs:', len(x['locations']), 'sample:', x['locations'][:5])

print('--- LibreOffice site-packages ---')
lo_sp = pathlib.Path(r'C:\Program Files\LibreOffice\program\python-core-3.10.19\lib\site-packages')
print('exists:', lo_sp.exists())
if lo_sp.exists():
    print([p.name for p in lo_sp.iterdir()])

print('--- Compare d_venv vs fastapi_venv ---')
dv = json.loads((scratch / 'd_venv.json').read_text(encoding='utf-8-sig'))
fv = json.loads((scratch / 'fastapi_venv.json').read_text(encoding='utf-8-sig'))
d_set = [(x['name'], x['version'], [pathlib.Path(e).name for e in x['executables']]) for x in dv['packages']]
f_set = [(x['name'], x['version'], [pathlib.Path(e).name for e in x['executables']]) for x in fv['packages']]
print('d_venv == fastapi_venv (names/versions/exes):', d_set == f_set)
for x in dv['packages']:
    print(' ', x['name'], x['version'], 'exes:', [pathlib.Path(e).name for e in x['executables']])
"@
```

**執行結果**

```text
Created At: 2026-12-23T19:35:45+08:00
Completed At: 2026-12-23T19:35:47+08:00
Command exited with code 0.

Command output:
antlr4-python3-runtime 4.9.3 locs: 1 sample: ['C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\antlr4']
matplotlib 3.8.4 locs: 4 sample: ['C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\matplotlib', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\matplotlib.libs', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\mpl_toolkits', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\pylab.py']
numba 0.59.1 locs: 1 sample: ['C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\numba']
torch 2.1.2+cu121 locs: 4 sample: ['C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\functorch', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\nvfuser', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torch', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchgen']
torchvision 0.16.2+cu121 locs: 199 sample: ['C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision-0.16.2+cu121.dist-info\\LICENSE', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision-0.16.2+cu121.dist-info\\METADATA', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision-0.16.2+cu121.dist-info\\RECORD', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision-0.16.2+cu121.dist-info\\top_level.txt']
--- LibreOffice site-packages ---
exists: True
['README.txt']
--- Compare d_venv vs fastapi_venv ---
d_venv == fastapi_venv (names/versions/exes): False
  annotated-doc 0.0.4 exes: []
  annotated-types 0.7.0 exes: []
  anyio 4.13.0 exes: []
  click 8.4.1 exes: []
  colorama 0.4.6 exes: []
  exceptiongroup 1.3.1 exes: []
  fastapi 0.136.3 exes: ['fastapi.exe']
  h11 0.16.0 exes: []
  idna 3.17 exes: ['idna.exe']
  pip 26.1.2 exes: ['t32.exe', 't64-arm.exe', 't64.exe', 'w32.exe', 'w64-arm.exe', 'w64.exe', 'pip.exe', 'pip3.10.exe', 'pip3.exe']
  pydantic 2.13.4 exes: []
  pydantic_core 2.46.4 exes: []
  setuptools 63.2.0 exes: ['cli-32.exe', 'cli-64.exe', 'cli-arm64.exe', 'cli.exe', 'gui-32.exe', 'gui-64.exe', 'gui-arm64.exe', 'gui.exe']
  starlette 1.2.1 exes: []
  typing-inspection 0.4.2 exes: []
  typing_extensions 4.15.0 exes: []
  uvicorn 0.48.0 exes: ['uvicorn.exe']
```

### 指令 #9：比對 d_venv / fastapi_venv 版本差異並讀取 numba / pygrun 檔頭

- **工具摘要**：`Compare venvs and check torchvision/scripts`
- **執行時間**：`2026-12-23 19:35:47` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
$py = "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe"
$scratch = "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch"
& $py -c @"
import json, pathlib
scratch = pathlib.Path(r'$scratch')

dv = json.loads((scratch / 'd_venv.json').read_text(encoding='utf-8-sig'))
fv = json.loads((scratch / 'fastapi_venv.json').read_text(encoding='utf-8-sig'))
d_map = {x['name']: x['version'] for x in dv['packages']}
f_map = {x['name']: x['version'] for x in fv['packages']}
for k in sorted(set(d_map) | set(f_map)):
    if d_map.get(k) != f_map.get(k):
        print(f'DIFF {k}: d_venv={d_map.get(k)} | fastapi_venv={f_map.get(k)}')

sd = json.loads((scratch / 'sd_webui_venv.json').read_text(encoding='utf-8-sig'))
tv = [x for x in sd['packages'] if x['name'].lower() == 'torchvision'][0]
print('torchvision dist_info:', tv['dist_info'])
print('torchvision sample locs:', tv['locations'][:5], '...', tv['locations'][-5:])

for p in [r'C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\numba',
          r'C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\pygrun']:
    pp = pathlib.Path(p)
    print(p, 'first lines:', pp.read_text(encoding='utf-8', errors='replace').splitlines()[:5])
"@
```

**執行結果**

```text
Created At: 2026-12-23T19:35:51+08:00
Completed At: 2026-12-23T19:35:55+08:00
Command exited with code 0.

Command output:
DIFF idna: d_venv=3.17 | fastapi_venv=3.16
DIFF pip: d_venv=26.1.2 | fastapi_venv=22.2.1
DIFF starlette: d_venv=1.2.1 | fastapi_venv=1.1.0
torchvision dist_info: C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\lib\site-packages\torchvision-0.16.2+cu121.dist-info
torchvision sample locs: ['C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision-0.16.2+cu121.dist-info\\LICENSE', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision-0.16.2+cu121.dist-info\\METADATA', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision-0.16.2+cu121.dist-info\\RECORD', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision-0.16.2+cu121.dist-info\\top_level.txt'] ... ['C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision\\tv_tensors\\_tv_tensor.py', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision\\tv_tensors\\_video.py', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision\\utils.py', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision\\version.py', 'C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Lib\\site-packages\\torchvision\\zlib.dll']
C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\numba first lines: ['#!C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Scripts\\python.exe', '# -*- coding: UTF-8 -*-', 'from __future__ import print_function, division, absolute_import', '', 'from numba.misc.numba_entry import main']
C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\pygrun first lines: ['#!C:\\Users\\KSUEDU\\Desktop\\stable-diffusion-webui\\venv\\Scripts\\python.exe', "__author__ = 'jszheng'", 'import optparse', 'import sys', 'import os']
```

### 指令 #10：執行 generate_report.py 產生 MyPythonPackages.md

- **工具摘要**：`Generate MyPythonPackages.md report`
- **執行時間**：`2026-12-23 19:36:20` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
$env:PYTHONIOENCODING = "utf-8"
& "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe" "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\generate_report.py"
```

**執行結果**

```text
Created At: 2026-12-23T19:36:21+08:00
Completed At: 2026-12-23T19:36:29+08:00
Command exited with code 0.

Command output:
Wrote C:\Users\KSUEDU\MyPythonPackages.md (290 lines, 37865 bytes)
[system_py310] pkgs=6, max_locs=9, unclaimed=[]
[d_venv] pkgs=17, max_locs=3, unclaimed=['activate', 'activate.bat', 'Activate.ps1', 'deactivate.bat', 'python.exe', 'pythonw.exe']
[fastapi_venv] pkgs=17, max_locs=3, unclaimed=['activate', 'activate.bat', 'Activate.ps1', 'deactivate.bat', 'python.exe', 'pythonw.exe']
[sd_webui_venv] pkgs=120, max_locs=4, unclaimed=['activate', 'activate.bat', 'Activate.ps1', 'deactivate.bat', 'pygrun', 'python.exe', 'pythonw.exe']
[libreoffice_py] pkgs=0, max_locs=0, unclaimed=[]
```

---

## 階段三：D:\agy 目錄檢查與報告備份

### 指令 #11：檢查 D:\agy 目錄內容與 Python 環境

- **工具摘要**：`Inspect D:\agy for Python environments`
- **執行時間**：`2026-12-23 19:40:03` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
Write-Host "=== D:\agy top-level ==="
Get-ChildItem "D:\agy" -Force -ErrorAction SilentlyContinue | Select-Object Mode, Name, Length | Format-Table -AutoSize

Write-Host "`n=== Search D:\agy for python.exe / pyvenv.cfg / conda / uv / pip / site-packages ==="
Get-ChildItem "D:\agy" -Filter "python.exe" -Recurse -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }
Get-ChildItem "D:\agy" -Filter "pyvenv.cfg" -Recurse -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }
Get-ChildItem "D:\agy" -Filter "site-packages" -Directory -Recurse -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }
Get-ChildItem "D:\agy" -Filter "*.whl" -Recurse -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }
```

**執行結果**

```text
Created At: 2026-12-23T19:40:29+08:00
Completed At: 2026-12-23T19:40:34+08:00
Command exited with code 0.

Command output:
=== D:\agy top-level ===

=== Search D:\agy for python.exe / pyvenv.cfg / conda / uv / pip / site-packages ===
```

### 指令 #12：確認 D:\agy 為空目錄並全碟遞迴搜尋 D:\

- **工具摘要**：`Verify D:\agy and search all of D:\`
- **執行時間**：`2026-12-23 19:40:34` (UTC+8)
- **Exit Code**：`1`

**執行指令（PowerShell）**

```powershell
Write-Host "=== Test D:\agy ==="
Get-Item "D:\agy" -Force | Format-List FullName, Attributes, CreationTime, LastWriteTime
Write-Host "=== cmd dir /a D:\agy ==="
cmd /c "dir /a D:\agy"
Write-Host "`n=== Full recursive search on D:\ for pyvenv.cfg & python.exe ==="
Get-ChildItem "D:\" -Filter "pyvenv.cfg" -Recurse -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }
Get-ChildItem "D:\" -Filter "python.exe" -Recurse -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }
```

**執行結果**

```text
Created At: 2026-12-23T19:40:38+08:00
Completed At: 2026-12-23T19:40:43+08:00
Command exited with code 1.

Command output:
=== Test D:\agy ===


FullName      : D:\agy
Attributes    : Directory
CreationTime  : 12/16/2026 8:22:25 PM
LastWriteTime : 12/16/2026 8:22:25 PM



=== cmd dir /a D:\agy ===
 Volume in drive D is DATA
 Volume Serial Number is 8EFC-01F8

 Directory of D:\agy

12/16/2026  08:22 PM    <DIR>          .
12/23/2026  07:31 PM    <DIR>          ..
               0 File(s)              0 bytes
               2 Dir(s)  952,276,086,784 bytes free

=== Full recursive search on D:\ for pyvenv.cfg & python.exe ===
D:\.venv\pyvenv.cfg
D:\myFirstFastapi\.venv\pyvenv.cfg
D:\.venv\Scripts\python.exe
D:\myFirstFastapi\.venv\Scripts\python.exe
```

### 指令 #13：定位 agy.exe 執行檔與設定資料夾

- **工具摘要**：`Locate agy binary and config directory`
- **執行時間**：`2026-12-23 19:41:20` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
Get-Command agy -All -ErrorAction SilentlyContinue | Select-Object Name, Source, CommandType | Format-Table -AutoSize
Get-Item "$env:USERPROFILE\.gemini\antigravity-cli" -ErrorAction SilentlyContinue | Format-List FullName, Attributes
(Get-ChildItem "$env:USERPROFILE\.gemini\antigravity-cli" -Force -ErrorAction SilentlyContinue).Name
```

**執行結果**

```text
Created At: 2026-12-23T19:41:25+08:00
Completed At: 2026-12-23T19:41:27+08:00
Command exited with code 0.

Command output:

Name    Source                                        CommandType
----    ------                                        -----------
agy.exe C:\Users\KSUEDU\AppData\Local\agy\bin\agy.exe Application




FullName   : C:\Users\KSUEDU\.gemini\antigravity-cli
Attributes : Directory



annotations
bin
brain
builtin
cache
conversations
crashes
daemon
implicit
log
media_cas
presence
updater
cli.log
conversation_summaries.db
conversation_summaries.db-shm
conversation_summaries.db-wal
history.jsonl
installation_id
jetski_state.pbtxt
last_check.timestamp
settings.json
```

### 指令 #14：將 MyPythonPackages.md 複製到 D:\agy\

- **工具摘要**：`Copy MyPythonPackages.md to D:\agy`
- **執行時間**：`2026-12-23 19:42:17` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
Copy-Item -Path "C:\Users\KSUEDU\MyPythonPackages.md" -Destination "D:\agy\MyPythonPackages.md" -Force
Get-Item "C:\Users\KSUEDU\MyPythonPackages.md", "D:\agy\MyPythonPackages.md" | Select-Object FullName, Length, LastWriteTime | Format-Table -AutoSize
```

**執行結果**

```text
Created At: 2026-12-23T19:42:34+08:00
Completed At: 2026-12-23T19:42:37+08:00
Command exited with code 0.

Command output:

FullName                            Length LastWriteTime        
--------                            ------ -------------        
C:\Users\KSUEDU\MyPythonPackages.md  37865 12/23/2026 7:36:29 PM
D:\agy\MyPythonPackages.md           37865 12/23/2026 7:36:29 PM
```

---

## 階段四：圖表繪製、16:9 PowerPoint 報告製作與除錯

### 指令 #15：檢視 D:\A130E113的報告 與偵測 PPTX/繪圖/Office 工具

- **工具摘要**：`Inspect report folder and PPTX tools`
- **執行時間**：`2026-12-23 19:44:53` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
Write-Host "=== D:\A130E113的報告 contents ==="
Get-ChildItem "D:\A130E113的報告" -Force -ErrorAction SilentlyContinue | Select-Object Mode, Name, Length, LastWriteTime | Format-Table -AutoSize

Write-Host "`n=== Check python-pptx / PowerPoint / LibreOffice ==="
$py = "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe"
& $py -c "import importlib.util; print('pptx:', bool(importlib.util.find_spec('pptx'))); print('PIL:', bool(importlib.util.find_spec('PIL'))); print('matplotlib:', bool(importlib.util.find_spec('matplotlib'))); print('win32com:', bool(importlib.util.find_spec('win32com')))"
$sdpy = "C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\python.exe"
& $sdpy -c "import importlib.util; print('sd PIL:', bool(importlib.util.find_spec('PIL'))); print('sd matplotlib:', bool(importlib.util.find_spec('matplotlib')))"
Write-Host "PowerPoint installed:" (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE")
Write-Host "LibreOffice soffice:" (Test-Path "C:\Program Files\LibreOffice\program\soffice.exe")
Write-Host "pdftoppm:" (Get-Command pdftoppm -ErrorAction SilentlyContinue | ForEach-Object Source)
```

**執行結果**

```text
Created At: 2026-12-23T19:44:59+08:00
Completed At: 2026-12-23T19:45:01+08:00
Command exited with code 0.

Command output:
=== D:\A130E113的報告 contents ===

Mode   Name                   Length LastWriteTime        
----   ----                   ------ -------------        
-a---- 0-1.png               1454372 12/9/2026 9:18:45 PM 
-a---- 0.png                 1367780 12/9/2026 9:02:29 PM 
-a---- 1.jpg                  231390 12/2/2026 8:48:37 PM 
-a---- 1.png                   43223 12/2/2026 8:55:12 PM 
-a---- 10-1.png                41775 12/2/2026 9:13:14 PM 
-a---- 10-2.png                21493 12/2/2026 9:13:51 PM 
-a---- 10-3.png                17113 12/2/2026 9:14:32 PM 
-a---- 11.png                  75190 12/2/2026 9:16:09 PM 
-a---- 2.png                   44565 12/2/2026 8:59:40 PM 
-a---- 21-1.png                49823 12/9/2026 8:38:15 PM 
-a---- 21-2.png                60020 12/9/2026 8:38:57 PM 
-a---- 22.png                 134658 12/9/2026 8:58:25 PM 
-a---- 23-1.png                33698 12/9/2026 9:22:08 PM 
-a---- 23-2.png                62791 12/9/2026 9:23:03 PM 
-a---- 25-1.png                83529 12/16/2026 8:30:13 PM
-a---- 25-2.png                90133 12/16/2026 8:30:33 PM
-a---- 25-3.png                36376 12/16/2026 9:08:22 PM
-a---- 25.png                  91603 12/16/2026 8:26:58 PM
-a---- 26-1.png                 6790 12/16/2026 9:23:17 PM
-a---- 26-2.png                13218 12/16/2026 9:23:32 PM
-a---- 26-3.png                27947 12/16/2026 9:24:06 PM
-a---- 26-4.png                13045 12/16/2026 9:24:26 PM
-a---- 26-5.png                26988 12/16/2026 9:24:40 PM
-a---- 3.png                   43179 12/2/2026 9:00:13 PM 
-a---- 31.png                 116090 12/23/2026 7:38:27 PM
-a---- 4.png                   58440 12/2/2026 9:01:19 PM 
-a---- 5.png                   59847 12/2/2026 9:01:41 PM 
-a---- 6.png                   40575 12/2/2026 9:02:01 PM 
-a---- 7.png                   17541 12/2/2026 9:08:23 PM 
-a---- 8.png                   92264 12/2/2026 9:09:39 PM 
-a---- 9.png                   24309 12/2/2026 9:10:09 PM 
-a---- powershell.pptx        449211 12/16/2026 9:26:07 PM
-a---- 線性代數    A130E113.pptx  387455 11/18/2026 9:12:23 PM
-a---- 非監督.pptx              1675393 12/2/2026 9:20:11 PM 
-a---- 非監督學習關聯規則分析.pptx      1994487 12/9/2026 9:24:25 PM 



=== Check python-pptx / PowerPoint / LibreOffice ===
pptx: False
PIL: False
matplotlib: False
win32com: True
sd PIL: True
sd matplotlib: True
PowerPoint installed: True
LibreOffice soffice: True
pdftoppm: 
```

### 指令 #16：確認 matplotlib 可用的繁體中文字型（Microsoft JhengHei）

- **工具摘要**：`Check Chinese fonts for matplotlib`
- **執行時間**：`2026-12-23 19:45:05` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
$sdpy = "C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\python.exe"
& $sdpy -c "import matplotlib.font_manager as fm; hits = [f.name for f in fm.fontManager.ttflist if 'JhengHei' in f.name or 'YaHei' in f.name or 'MingLiU' in f.name]; print(sorted(set(hits)))"
$py = "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe"
& $py -c "import pathlib; print('MyPythonPackages.md exists:', pathlib.Path(r'C:\Users\KSUEDU\MyPythonPackages.md').exists())"
```

**執行結果**

```text
Created At: 2026-12-23T19:45:30+08:00
Completed At: 2026-12-23T19:45:34+08:00
Command exited with code 0.

Command output:
['Microsoft JhengHei', 'Microsoft YaHei', 'MingLiU', 'MingLiU-ExtB']
MyPythonPackages.md exists: True
```

### 指令 #17：執行 dump_envs.py 與 make_charts.py 產生 JSON 與兩張圖表

- **工具摘要**：`Dump env data and render charts`
- **執行時間**：`2026-12-23 19:45:53` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
$env:PYTHONIOENCODING = "utf-8"
$scratch = "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch"
& "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe" "$scratch\dump_envs.py"
& "C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\python.exe" "$scratch\make_charts.py"
```

**執行結果**

```text
Created At: 2026-12-23T19:45:57+08:00
Completed At: 2026-12-23T19:46:07+08:00
Command exited with code 0.

Command output:
Saved C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\all_envs.json envs: 5
Charts generated. Total categorized: 120 {'AI / 深度學習': 23, '工具 / 設定與其他': 37, 'Web / API 與 UI': 33, '影像 / 視覺與繪圖': 15, '科學計算 / 數值': 12}
```

### 指令 #18：第 1 次執行 build_pptx.py（遭遇 raw string 尾端反斜線 SyntaxError）

- **工具摘要**：`Build PowerPoint deck and export slides`
- **執行時間**：`2026-12-23 19:47:06` (UTC+8)
- **Exit Code**：`1`

**執行指令（PowerShell）**

```powershell
$env:PYTHONIOENCODING = "utf-8"
& "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe" "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py"
```

**執行結果**

```text
Created At: 2026-12-23T19:47:09+08:00
Completed At: 2026-12-23T19:47:16+08:00
Command exited with code 1.

Command output:
  File "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py", line 542
    r"CLI 執行檔共同目錄：C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\",
    ^
SyntaxError: unterminated string literal (detected at line 542)
```

### 指令 #19：第 2 次執行 build_pptx.py（遭遇 table Cell WordWrap COM 例外）

- **工具摘要**：`Build PowerPoint deck and export slides`
- **執行時間**：`2026-12-23 19:47:35` (UTC+8)
- **Exit Code**：`1`

**執行指令（PowerShell）**

```powershell
$env:PYTHONIOENCODING = "utf-8"
& "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe" "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py"
```

**執行結果**

```text
Created At: 2026-12-23T19:47:37+08:00
Completed At: 2026-12-23T19:47:57+08:00
Command exited with code 1.

Command output:
Traceback (most recent call last):
  File "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py", line 712, in <module>
    build_deck()
  File "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py", line 293, in build_deck
    set_cell(tbl3.Cell(r_idx, c_idx), val, size=9.8 if not is_hdr else 10, color=txt_c,
  File "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py", line 152, in set_cell
    tf.WordWrap = MSO_TRUE
  File "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\lib\site-packages\win32com\client\dynamic.py", line 677, in __setattr__
    self._oleobj_.Invoke(entry.dispid, 0, invoke_type, 0, value)
pywintypes.com_error: (-2147352567, '發生例外狀況。', (0, None, '指定值已超出範圍。', None, 0, -2147024809), None)
```

### 指令 #20：第 3 次執行 build_pptx.py（成功產生 12 頁 PPTX 與 12 張 PNG）

- **工具摘要**：`Build PowerPoint deck and export slides`
- **執行時間**：`2026-12-23 19:48:11` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
$env:PYTHONIOENCODING = "utf-8"
& "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe" "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py"
```

**執行結果**

```text
Created At: 2026-12-23T19:48:19+08:00
Tool is running as a background task with task id: e5357223-46c0-4978-be01-66839d317b0f/task-80
Task Description: $env:PYTHONIOENCODING = "utf-8"
& "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe" "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py"
Task logs are available at: file:///C:/Users/KSUEDU/.gemini/antigravity-cli/brain/e5357223-46c0-4978-be01-66839d317b0f/.system_generated/tasks/task-80.log

--- 背景任務完成輸出 ---
Saved PPTX: D:\A130E113的報告\MyPythonPackages.pptx (12 slides)
Exported 12 PNG slides to C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\slides
（背景執行完成，耗時 1m17s）
```

### 指令 #21：修正 6 處排版細節後重新產生 12 頁 PPTX 與 PNG 縮圖

- **工具摘要**：`Rebuild PowerPoint deck with layout fixes`
- **執行時間**：`2026-12-23 19:50:24` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
$env:PYTHONIOENCODING = "utf-8"
& "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe" "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py"
```

**執行結果**

```text
Created At: 2026-12-23T19:50:27+08:00
Tool is running as a background task with task id: e5357223-46c0-4978-be01-66839d317b0f/task-101
Task Description: $env:PYTHONIOENCODING = "utf-8"
& "C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe" "C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\build_pptx.py"
Task logs are available at: file:///C:/Users/KSUEDU/.gemini/antigravity-cli/brain/e5357223-46c0-4978-be01-66839d317b0f/.system_generated/tasks/task-101.log

--- 背景任務完成輸出 ---
Saved PPTX: D:\A130E113的報告\MyPythonPackages.pptx (12 slides)
Exported 12 PNG slides to C:\Users\KSUEDU\.gemini\antigravity-cli\brain\e5357223-46c0-4978-be01-66839d317b0f\scratch\slides
（背景執行完成，耗時 58s）
```

### 指令 #22：驗證 MyPythonPackages.pptx 與兩份 MyPythonPackages.md 檔案大小

- **工具摘要**：`Verify output files and sizes`
- **執行時間**：`2026-12-23 19:53:23` (UTC+8)
- **Exit Code**：`0`

**執行指令（PowerShell）**

```powershell
Get-Item "D:\A130E113的報告\MyPythonPackages.pptx", "D:\agy\MyPythonPackages.md", "C:\Users\KSUEDU\MyPythonPackages.md" | Select-Object FullName, Length, LastWriteTime | Format-Table -AutoSize
```

**執行結果**

```text
Created At: 2026-12-23T19:53:29+08:00
Completed At: 2026-12-23T19:54:04+08:00
Command exited with code 0.

Command output:

FullName                             Length LastWriteTime        
--------                             ------ -------------        
D:\A130E113的報告\MyPythonPackages.pptx 305848 12/23/2026 7:52:56 PM
D:\agy\MyPythonPackages.md            37865 12/23/2026 7:36:29 PM
C:\Users\KSUEDU\MyPythonPackages.md   37865 12/23/2026 7:36:29 PM
```

---

## 附錄：執行過程使用的輔助 Python 腳本

下列腳本存放於對話暫存目錄 `scratch\`，供本報告流程呼叫使用：

| 腳本名稱 | 用途 |
| --- | --- |
| `collect_packages.py` | 透過 `importlib.metadata` 收集指定 Python 環境之套件、安裝目錄與執行檔 JSON |
| `generate_report.py` | 修正 `RECORD` 反斜線與區分 CLI／內建 `.exe`，產出 `MyPythonPackages.md` |
| `dump_envs.py` | 將 5 個 Python 環境的套件資料彙整為 `all_envs.json` 供圖表與簡報使用 |
| `make_charts.py` | 以 `matplotlib` 繪製環境比較橫條圖與 SD WebUI 套件用途分類圓餅圖 |
| `build_pptx.py` | 透過 PowerPoint COM (`win32com`) 建立 16:9 的 `MyPythonPackages.pptx` 並匯出縮圖 |

## 最終產出檔案總覽

| 檔案 | 路徑 | 說明 |
| --- | --- | --- |
| `MyPythonPackages.md` | `C:\Users\KSUEDU\MyPythonPackages.md` | 本機所有 Python 環境套件、目錄與執行檔完整清單 |
| `MyPythonPackages.md` | `D:\agy\MyPythonPackages.md` | 備份副本（依使用者指示複製至 `D:\agy`） |
| `MyPythonPackages.pptx` | `D:\A130E113的報告\MyPythonPackages.pptx` | 16:9 寬螢幕完整報告（12 頁） |
| `executionA.md` | `C:\Users\KSUEDU\executionA.md` | 本文件：完整執行指令與結果紀錄 |
| `executionA_4x3.pptx` | `C:\Users\KSUEDU\executionA_4x3.pptx` | 4:3 比例重點摘要簡報（12 頁，≤20 頁） |
| `executionA.docx` | `C:\Users\KSUEDU\executionA.docx` | 完整執行指令與結果 Word 報告 |
