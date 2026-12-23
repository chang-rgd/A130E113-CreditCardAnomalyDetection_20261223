# 本機已安裝的 Python 套件、目錄與執行檔清單

> 掃描時間：`2026-12-23 19:36:29`

## 環境總覽

| 環境名稱 | 類型 | Python 版本 | Python 執行檔位置 | 套件數 | CLI 執行檔數 |
| --- | --- | --- | --- | ---: | ---: |
| [系統 / 使用者 Python 3.10（預設環境）](#system_py310) | 系統/使用者安裝 | 3.10.6 | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe` | 6 | 7 |
| [D:\.venv（FastAPI 虛擬環境）](#d_venv) | 虛擬環境 (venv) | 3.10.6 | `D:\.venv\Scripts\python.exe` | 17 | 6 |
| [D:\myFirstFastapi\.venv（FastAPI 專案虛擬環境）](#fastapi_venv) | 虛擬環境 (venv) | 3.10.6 | `D:\myFirstFastapi\.venv\Scripts\python.exe` | 17 | 6 |
| [Stable Diffusion WebUI 虛擬環境](#sd_webui_venv) | 虛擬環境 (venv) | 3.10.6 | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\python.exe` | 120 | 32 |
| [LibreOffice 內建 Python](#libreoffice_py) | 應用程式內建 | 3.10.19 | `C:\Program Files\LibreOffice\program\python-core-3.10.19\bin\python.exe` | 0 | 0 |

> **補充說明**
> - `C:\Users\KSUEDU\AppData\Local\Microsoft\WindowsApps\python.exe` 與 `python3.exe` 為 **0 位元組的 Microsoft Store 別名（App Execution Alias）**，並非實際安裝的 Python。
> - 表格中的「執行檔位置」欄位優先列出 `Scripts\` 目錄下的 CLI 執行檔／腳本；套件內附的 `.exe`（例如 `pip`／`setuptools` 的啟動器範本、`pywin32` 的 `Pythonwin.exe` 與 `pythonservice.exe`、`torch` 的 `protoc.exe` 等）會以「（內建）」標註。
> - 本機未偵測到 Conda、Miniconda、Anaconda、pyenv、uv 或 pipx 工具。

> **兩個 FastAPI 虛擬環境版本差異**（其餘套件完全相同）：
> - `idna`：`D:\.venv` 為 `3.17`、`D:\myFirstFastapi\.venv` 為 `3.16`
> - `pip`：`D:\.venv` 為 `26.1.2`、`D:\myFirstFastapi\.venv` 為 `22.2.1`
> - `starlette`：`D:\.venv` 為 `1.2.1`、`D:\myFirstFastapi\.venv` 為 `1.1.0`

---

<a id="system_py310"></a>
## 1. 系統 / 使用者 Python 3.10（預設環境）

- **Python 執行檔**：`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\python.exe`
- **Python 版本**：`3.10.6`
- **環境根目錄 (`sys.prefix`)**：`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310`
- **套件目錄 (`site-packages`)**：`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310`、`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\lib\site-packages`
- **執行檔目錄 (`Scripts`)**：`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts`
- **已安裝套件數**：`6`
- **說明**：PATH 與 `py` 啟動器預設指向的 Python 環境。

| # | 套件名稱 | 版本 | 安裝目錄 / 模組路徑 | 執行檔位置 |
| ---: | --- | --- | --- | --- |
| 1 | `colorama` | `0.4.6` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\colorama` | — |
| 2 | `docx2pdf` | `0.1.8` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\docx2pdf` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts\docx2pdf.exe` |
| 3 | `pip` | `22.2.1` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pip` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts\pip.exe`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts\pip3.10.exe`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts\pip3.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pip\_vendor\distlib\t32.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pip\_vendor\distlib\t64-arm.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pip\_vendor\distlib\t64.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pip\_vendor\distlib\w32.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pip\_vendor\distlib\w64-arm.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pip\_vendor\distlib\w64.exe` |
| 4 | `pywin32` | `308` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\adodbapi`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\isapi`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pythoncom.py`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pythonwin`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pywin32.version.txt`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pywin32_system32`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\win32`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\win32com`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\win32comext` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts\pywin32_postinstall.py`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts\pywin32_testall.py`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pythonwin\Pythonwin.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\win32\pythonservice.exe` |
| 5 | `setuptools` | `63.2.0` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\_distutils_hack`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\pkg_resources`<br>`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\setuptools` | （內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\setuptools\cli-32.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\setuptools\cli-64.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\setuptools\cli-arm64.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\setuptools\cli.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\setuptools\gui-32.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\setuptools\gui-64.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\setuptools\gui-arm64.exe`<br>（內建）`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\setuptools\gui.exe` |
| 6 | `tqdm` | `4.67.0` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Lib\site-packages\tqdm` | `C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310\Scripts\tqdm.exe` |

---

<a id="d_venv"></a>
## 2. D:\.venv（FastAPI 虛擬環境）

- **Python 執行檔**：`D:\.venv\Scripts\python.exe`
- **Python 版本**：`3.10.6`
- **環境根目錄 (`sys.prefix`)**：`D:\.venv`
- **套件目錄 (`site-packages`)**：`D:\.venv`、`D:\.venv\lib\site-packages`
- **執行檔目錄 (`Scripts`)**：`D:\.venv\Scripts`
- **已安裝套件數**：`17`
- **說明**：基底 Python：`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310`（`include-system-site-packages = false`）。

| # | 套件名稱 | 版本 | 安裝目錄 / 模組路徑 | 執行檔位置 |
| ---: | --- | --- | --- | --- |
| 1 | `annotated-doc` | `0.0.4` | `D:\.venv\Lib\site-packages\annotated_doc` | — |
| 2 | `annotated-types` | `0.7.0` | `D:\.venv\Lib\site-packages\annotated_types` | — |
| 3 | `anyio` | `4.13.0` | `D:\.venv\Lib\site-packages\anyio` | — |
| 4 | `click` | `8.4.1` | `D:\.venv\Lib\site-packages\click` | — |
| 5 | `colorama` | `0.4.6` | `D:\.venv\Lib\site-packages\colorama` | — |
| 6 | `exceptiongroup` | `1.3.1` | `D:\.venv\Lib\site-packages\exceptiongroup` | — |
| 7 | `fastapi` | `0.136.3` | `D:\.venv\Lib\site-packages\fastapi` | `D:\.venv\Scripts\fastapi.exe` |
| 8 | `h11` | `0.16.0` | `D:\.venv\Lib\site-packages\h11` | — |
| 9 | `idna` | `3.17` | `D:\.venv\Lib\site-packages\idna` | `D:\.venv\Scripts\idna.exe` |
| 10 | `pip` | `26.1.2` | `D:\.venv\Lib\site-packages\pip` | `D:\.venv\Scripts\pip.exe`<br>`D:\.venv\Scripts\pip3.10.exe`<br>`D:\.venv\Scripts\pip3.exe`<br>（內建）`D:\.venv\Lib\site-packages\pip\_vendor\distlib\t32.exe`<br>（內建）`D:\.venv\Lib\site-packages\pip\_vendor\distlib\t64-arm.exe`<br>（內建）`D:\.venv\Lib\site-packages\pip\_vendor\distlib\t64.exe`<br>（內建）`D:\.venv\Lib\site-packages\pip\_vendor\distlib\w32.exe`<br>（內建）`D:\.venv\Lib\site-packages\pip\_vendor\distlib\w64-arm.exe`<br>（內建）`D:\.venv\Lib\site-packages\pip\_vendor\distlib\w64.exe` |
| 11 | `pydantic` | `2.13.4` | `D:\.venv\Lib\site-packages\pydantic` | — |
| 12 | `pydantic_core` | `2.46.4` | `D:\.venv\Lib\site-packages\pydantic_core` | — |
| 13 | `setuptools` | `63.2.0` | `D:\.venv\Lib\site-packages\_distutils_hack`<br>`D:\.venv\Lib\site-packages\pkg_resources`<br>`D:\.venv\Lib\site-packages\setuptools` | （內建）`D:\.venv\Lib\site-packages\setuptools\cli-32.exe`<br>（內建）`D:\.venv\Lib\site-packages\setuptools\cli-64.exe`<br>（內建）`D:\.venv\Lib\site-packages\setuptools\cli-arm64.exe`<br>（內建）`D:\.venv\Lib\site-packages\setuptools\cli.exe`<br>（內建）`D:\.venv\Lib\site-packages\setuptools\gui-32.exe`<br>（內建）`D:\.venv\Lib\site-packages\setuptools\gui-64.exe`<br>（內建）`D:\.venv\Lib\site-packages\setuptools\gui-arm64.exe`<br>（內建）`D:\.venv\Lib\site-packages\setuptools\gui.exe` |
| 14 | `starlette` | `1.2.1` | `D:\.venv\Lib\site-packages\starlette` | — |
| 15 | `typing-inspection` | `0.4.2` | `D:\.venv\Lib\site-packages\typing_inspection` | — |
| 16 | `typing_extensions` | `4.15.0` | `D:\.venv\Lib\site-packages\typing_extensions.py` | — |
| 17 | `uvicorn` | `0.48.0` | `D:\.venv\Lib\site-packages\uvicorn` | `D:\.venv\Scripts\uvicorn.exe` |

### `Scripts` 目錄中其他檔案（未對應至個別套件 entry point）

- `D:\.venv\Scripts\activate`
- `D:\.venv\Scripts\activate.bat`
- `D:\.venv\Scripts\Activate.ps1`
- `D:\.venv\Scripts\deactivate.bat`
- `D:\.venv\Scripts\python.exe`
- `D:\.venv\Scripts\pythonw.exe`

---

<a id="fastapi_venv"></a>
## 3. D:\myFirstFastapi\.venv（FastAPI 專案虛擬環境）

- **Python 執行檔**：`D:\myFirstFastapi\.venv\Scripts\python.exe`
- **Python 版本**：`3.10.6`
- **環境根目錄 (`sys.prefix`)**：`D:\myFirstFastapi\.venv`
- **套件目錄 (`site-packages`)**：`D:\myFirstFastapi\.venv`、`D:\myFirstFastapi\.venv\lib\site-packages`
- **執行檔目錄 (`Scripts`)**：`D:\myFirstFastapi\.venv\Scripts`
- **已安裝套件數**：`17`
- **說明**：基底 Python：`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310`（`include-system-site-packages = false`）。

| # | 套件名稱 | 版本 | 安裝目錄 / 模組路徑 | 執行檔位置 |
| ---: | --- | --- | --- | --- |
| 1 | `annotated-doc` | `0.0.4` | `D:\myFirstFastapi\.venv\Lib\site-packages\annotated_doc` | — |
| 2 | `annotated-types` | `0.7.0` | `D:\myFirstFastapi\.venv\Lib\site-packages\annotated_types` | — |
| 3 | `anyio` | `4.13.0` | `D:\myFirstFastapi\.venv\Lib\site-packages\anyio` | — |
| 4 | `click` | `8.4.1` | `D:\myFirstFastapi\.venv\Lib\site-packages\click` | — |
| 5 | `colorama` | `0.4.6` | `D:\myFirstFastapi\.venv\Lib\site-packages\colorama` | — |
| 6 | `exceptiongroup` | `1.3.1` | `D:\myFirstFastapi\.venv\Lib\site-packages\exceptiongroup` | — |
| 7 | `fastapi` | `0.136.3` | `D:\myFirstFastapi\.venv\Lib\site-packages\fastapi` | `D:\myFirstFastapi\.venv\Scripts\fastapi.exe` |
| 8 | `h11` | `0.16.0` | `D:\myFirstFastapi\.venv\Lib\site-packages\h11` | — |
| 9 | `idna` | `3.16` | `D:\myFirstFastapi\.venv\Lib\site-packages\idna` | `D:\myFirstFastapi\.venv\Scripts\idna.exe` |
| 10 | `pip` | `22.2.1` | `D:\myFirstFastapi\.venv\Lib\site-packages\pip` | `D:\myFirstFastapi\.venv\Scripts\pip.exe`<br>`D:\myFirstFastapi\.venv\Scripts\pip3.10.exe`<br>`D:\myFirstFastapi\.venv\Scripts\pip3.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\pip\_vendor\distlib\t32.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\pip\_vendor\distlib\t64-arm.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\pip\_vendor\distlib\t64.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\pip\_vendor\distlib\w32.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\pip\_vendor\distlib\w64-arm.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\pip\_vendor\distlib\w64.exe` |
| 11 | `pydantic` | `2.13.4` | `D:\myFirstFastapi\.venv\Lib\site-packages\pydantic` | — |
| 12 | `pydantic_core` | `2.46.4` | `D:\myFirstFastapi\.venv\Lib\site-packages\pydantic_core` | — |
| 13 | `setuptools` | `63.2.0` | `D:\myFirstFastapi\.venv\Lib\site-packages\_distutils_hack`<br>`D:\myFirstFastapi\.venv\Lib\site-packages\pkg_resources`<br>`D:\myFirstFastapi\.venv\Lib\site-packages\setuptools` | （內建）`D:\myFirstFastapi\.venv\Lib\site-packages\setuptools\cli-32.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\setuptools\cli-64.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\setuptools\cli-arm64.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\setuptools\cli.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\setuptools\gui-32.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\setuptools\gui-64.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\setuptools\gui-arm64.exe`<br>（內建）`D:\myFirstFastapi\.venv\Lib\site-packages\setuptools\gui.exe` |
| 14 | `starlette` | `1.1.0` | `D:\myFirstFastapi\.venv\Lib\site-packages\starlette` | — |
| 15 | `typing-inspection` | `0.4.2` | `D:\myFirstFastapi\.venv\Lib\site-packages\typing_inspection` | — |
| 16 | `typing_extensions` | `4.15.0` | `D:\myFirstFastapi\.venv\Lib\site-packages\typing_extensions.py` | — |
| 17 | `uvicorn` | `0.48.0` | `D:\myFirstFastapi\.venv\Lib\site-packages\uvicorn` | `D:\myFirstFastapi\.venv\Scripts\uvicorn.exe` |

### `Scripts` 目錄中其他檔案（未對應至個別套件 entry point）

- `D:\myFirstFastapi\.venv\Scripts\activate`
- `D:\myFirstFastapi\.venv\Scripts\activate.bat`
- `D:\myFirstFastapi\.venv\Scripts\Activate.ps1`
- `D:\myFirstFastapi\.venv\Scripts\deactivate.bat`
- `D:\myFirstFastapi\.venv\Scripts\python.exe`
- `D:\myFirstFastapi\.venv\Scripts\pythonw.exe`

---

<a id="sd_webui_venv"></a>
## 4. Stable Diffusion WebUI 虛擬環境

- **Python 執行檔**：`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\python.exe`
- **Python 版本**：`3.10.6`
- **環境根目錄 (`sys.prefix`)**：`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv`
- **套件目錄 (`site-packages`)**：`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv`、`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\lib\site-packages`
- **執行檔目錄 (`Scripts`)**：`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts`
- **已安裝套件數**：`120`
- **說明**：基底 Python：`C:\Users\KSUEDU\AppData\Local\Programs\Python\Python310`（`include-system-site-packages = false`）。

| # | 套件名稱 | 版本 | 安裝目錄 / 模組路徑 | 執行檔位置 |
| ---: | --- | --- | --- | --- |
| 1 | `accelerate` | `0.21.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\accelerate` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\accelerate-config.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\accelerate-launch.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\accelerate.exe` |
| 2 | `aenum` | `3.1.15` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\aenum` | — |
| 3 | `aiofiles` | `23.2.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\aiofiles` | — |
| 4 | `aiohttp` | `3.9.5` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\aiohttp` | — |
| 5 | `aiosignal` | `1.3.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\aiosignal` | — |
| 6 | `altair` | `5.3.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\altair` | — |
| 7 | `antlr4-python3-runtime` | `4.9.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\antlr4` | — |
| 8 | `anyio` | `3.7.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\anyio` | — |
| 9 | `async-timeout` | `4.0.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\async_timeout` | — |
| 10 | `attrs` | `23.2.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\attr`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\attrs` | — |
| 11 | `blendmodes` | `2022` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\blendmodes` | — |
| 12 | `certifi` | `2024.2.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\certifi` | — |
| 13 | `charset-normalizer` | `3.3.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\charset_normalizer` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\normalizer.exe` |
| 14 | `clean-fid` | `0.1.35` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\cleanfid` | — |
| 15 | `click` | `8.1.7` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\click` | — |
| 16 | `clip` | `1.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\clip`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\README.md` | — |
| 17 | `colorama` | `0.4.6` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\colorama` | — |
| 18 | `contourpy` | `1.2.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\contourpy` | — |
| 19 | `cycler` | `0.12.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\cycler` | — |
| 20 | `deprecation` | `2.1.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\deprecation.py` | — |
| 21 | `diskcache` | `5.6.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\diskcache` | — |
| 22 | `einops` | `0.4.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\einops` | — |
| 23 | `exceptiongroup` | `1.2.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\exceptiongroup` | — |
| 24 | `facexlib` | `0.3.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\facexlib` | — |
| 25 | `fastapi` | `0.94.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\fastapi` | — |
| 26 | `ffmpy` | `0.3.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\ffmpy.py` | — |
| 27 | `filelock` | `3.14.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\filelock` | — |
| 28 | `filterpy` | `1.4.5` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\filterpy` | — |
| 29 | `fonttools` | `4.51.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\fontTools` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\fonttools.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\pyftmerge.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\pyftsubset.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\ttx.exe` |
| 30 | `frozenlist` | `1.4.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\frozenlist` | — |
| 31 | `fsspec` | `2024.3.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\fsspec` | — |
| 32 | `ftfy` | `6.2.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\CHANGELOG.md`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\ftfy`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\README.md` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\ftfy.exe` |
| 33 | `gitdb` | `4.0.11` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\gitdb` | — |
| 34 | `GitPython` | `3.1.32` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\git` | — |
| 35 | `gradio` | `3.41.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\gradio` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\gradio.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\upload_theme.exe` |
| 36 | `gradio_client` | `0.5.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\gradio_client` | — |
| 37 | `h11` | `0.12.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\h11` | — |
| 38 | `httpcore` | `0.15.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\httpcore` | — |
| 39 | `httpx` | `0.24.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\httpx` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\httpx.exe` |
| 40 | `huggingface-hub` | `0.23.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\huggingface_hub` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\huggingface-cli.exe` |
| 41 | `idna` | `3.7` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\idna` | — |
| 42 | `imageio` | `2.34.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\imageio` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\imageio_download_bin.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\imageio_remove_bin.exe` |
| 43 | `importlib_resources` | `6.4.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\importlib_resources` | — |
| 44 | `inflection` | `0.5.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\inflection`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\inflection.py` | — |
| 45 | `Jinja2` | `3.1.4` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\jinja2` | — |
| 46 | `jsonmerge` | `1.8.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\jsonmerge` | — |
| 47 | `jsonschema` | `4.22.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\jsonschema` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\jsonschema.exe` |
| 48 | `jsonschema-specifications` | `2023.12.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\jsonschema_specifications` | — |
| 49 | `kiwisolver` | `1.4.5` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\kiwisolver` | — |
| 50 | `kornia` | `0.6.7` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\kornia`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\test` | — |
| 51 | `lark` | `1.1.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\lark` | — |
| 52 | `lazy_loader` | `0.4` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\lazy_loader` | — |
| 53 | `lightning-utilities` | `0.11.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\lightning_utilities` | — |
| 54 | `llvmlite` | `0.42.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\llvmlite` | — |
| 55 | `MarkupSafe` | `2.1.5` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\markupsafe` | — |
| 56 | `matplotlib` | `3.8.4` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\matplotlib`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\matplotlib.libs`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\mpl_toolkits`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pylab.py` | — |
| 57 | `mpmath` | `1.3.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\mpmath` | — |
| 58 | `multidict` | `6.0.5` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\multidict` | — |
| 59 | `networkx` | `3.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\networkx` | — |
| 60 | `numba` | `0.59.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\numba` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\numba` |
| 61 | `numpy` | `1.26.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\numpy`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\numpy-1.26.2-cp310-cp310-win_amd64.whl`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\numpy.libs` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\f2py.exe` |
| 62 | `omegaconf` | `2.2.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\omegaconf`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pydevd_plugins` | — |
| 63 | `open-clip-torch` | `2.20.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\open_clip`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\training` | — |
| 64 | `opencv-python` | `4.9.0.80` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\cv2` | — |
| 65 | `orjson` | `3.10.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\orjson` | — |
| 66 | `packaging` | `24.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\packaging` | — |
| 67 | `pandas` | `2.2.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pandas`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pandas.libs` | — |
| 68 | `piexif` | `1.1.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\piexif` | — |
| 69 | `Pillow` | `9.5.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\PIL` | — |
| 70 | `pillow-avif-plugin` | `1.4.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pillow_avif` | — |
| 71 | `pip` | `22.2.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pip` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\pip.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\pip3.10.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\pip3.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pip\_vendor\distlib\t32.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pip\_vendor\distlib\t64-arm.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pip\_vendor\distlib\t64.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pip\_vendor\distlib\w32.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pip\_vendor\distlib\w64-arm.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pip\_vendor\distlib\w64.exe` |
| 72 | `pretty-errors` | `1.2.25` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pretty_errors` | — |
| 73 | `protobuf` | `3.20.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\google` | — |
| 74 | `psutil` | `5.9.5` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\psutil` | — |
| 75 | `pydantic` | `1.10.15` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pydantic` | — |
| 76 | `pydub` | `0.25.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pydub` | — |
| 77 | `pyparsing` | `3.1.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pyparsing` | — |
| 78 | `python-dateutil` | `2.9.0.post0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\dateutil` | — |
| 79 | `python-multipart` | `0.0.9` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\multipart` | — |
| 80 | `pytorch-lightning` | `1.9.4` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\lightning_fabric`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pytorch_lightning` | — |
| 81 | `pytz` | `2024.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pytz` | — |
| 82 | `PyWavelets` | `1.6.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pywt` | — |
| 83 | `PyYAML` | `6.0.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\_yaml`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\yaml` | — |
| 84 | `referencing` | `0.35.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\referencing` | — |
| 85 | `regex` | `2024.5.10` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\regex` | — |
| 86 | `requests` | `2.31.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\requests` | — |
| 87 | `resize-right` | `0.0.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\resize_right` | — |
| 88 | `rpds-py` | `0.18.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\rpds` | — |
| 89 | `safetensors` | `0.4.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\safetensors` | — |
| 90 | `scikit-image` | `0.21.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\skimage` | — |
| 91 | `scipy` | `1.13.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\scipy`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\scipy-1.13.0-cp310-cp310-win_amd64.whl`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\scipy.libs` | — |
| 92 | `semantic-version` | `2.10.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\semantic_version` | — |
| 93 | `sentencepiece` | `0.2.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\sentencepiece` | — |
| 94 | `setuptools` | `63.2.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\_distutils_hack`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\pkg_resources`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\setuptools` | （內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\setuptools\cli-32.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\setuptools\cli-64.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\setuptools\cli-arm64.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\setuptools\cli.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\setuptools\gui-32.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\setuptools\gui-64.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\setuptools\gui-arm64.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\setuptools\gui.exe` |
| 95 | `six` | `1.16.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\six.py` | — |
| 96 | `smmap` | `5.0.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\smmap` | — |
| 97 | `sniffio` | `1.3.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\sniffio` | — |
| 98 | `spandrel` | `0.1.6` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\spandrel` | — |
| 99 | `starlette` | `0.26.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\starlette` | — |
| 100 | `sympy` | `1.12` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\isympy.py`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\sympy` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\isympy.exe` |
| 101 | `tifffile` | `2024.5.10` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\tifffile` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\lsm2bin.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\tiff2fsspec.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\tiffcomment.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\tifffile.exe` |
| 102 | `timm` | `0.9.16` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\timm` | — |
| 103 | `tokenizers` | `0.13.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\tokenizers` | — |
| 104 | `tomesd` | `0.1.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\tomesd` | — |
| 105 | `toolz` | `0.12.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\tlz`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\toolz` | — |
| 106 | `torch` | `2.1.2+cu121` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\functorch`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\nvfuser`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\torch`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\torchgen` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\convert-caffe2-to-onnx.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\convert-onnx-to-caffe2.exe`<br>`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\torchrun.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\torch\bin\nvfuser_tests.exe`<br>（內建）`C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\torch\bin\protoc.exe` |
| 107 | `torchdiffeq` | `0.2.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\torchdiffeq` | — |
| 108 | `torchmetrics` | `1.4.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\torchmetrics` | — |
| 109 | `torchsde` | `0.2.6` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\torchsde` | — |
| 110 | `torchvision` | `0.16.2+cu121` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\torchvision` | — |
| 111 | `tqdm` | `4.66.4` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\tqdm` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\tqdm.exe` |
| 112 | `trampoline` | `0.1.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\trampoline` | — |
| 113 | `transformers` | `4.30.2` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\transformers` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\transformers-cli.exe` |
| 114 | `typing_extensions` | `4.11.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\typing_extensions.py` | — |
| 115 | `tzdata` | `2024.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\tzdata` | — |
| 116 | `urllib3` | `2.2.1` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\urllib3` | — |
| 117 | `uvicorn` | `0.29.0` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\uvicorn` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\uvicorn.exe` |
| 118 | `wcwidth` | `0.2.13` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\wcwidth` | — |
| 119 | `websockets` | `11.0.3` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\websockets` | — |
| 120 | `yarl` | `1.9.4` | `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Lib\site-packages\yarl` | — |

### `Scripts` 目錄中其他檔案（未對應至個別套件 entry point）

- `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\activate`
- `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\activate.bat`
- `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\Activate.ps1`
- `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\deactivate.bat`
- `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\pygrun`
- `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\python.exe`
- `C:\Users\KSUEDU\Desktop\stable-diffusion-webui\venv\Scripts\pythonw.exe`

---

<a id="libreoffice_py"></a>
## 5. LibreOffice 內建 Python

- **Python 執行檔**：`C:\Program Files\LibreOffice\program\python-core-3.10.19\bin\python.exe`
- **Python 版本**：`3.10.19`
- **環境根目錄 (`sys.prefix`)**：`C:\Program Files\LibreOffice\program\python-core-3.10.19`
- **套件目錄 (`site-packages`)**：`C:\Program Files\LibreOffice\program\python-core-3.10.19`、`C:\Program Files\LibreOffice\program\python-core-3.10.19\lib\site-packages`
- **已安裝套件數**：`0`
- **說明**：隨 LibreOffice 附帶的嵌入式 Python，未額外安裝第三方 pip 套件（`site-packages` 內僅有 `README.txt`）。

*（此環境未安裝任何透過 pip 管理的第三方套件。）*
