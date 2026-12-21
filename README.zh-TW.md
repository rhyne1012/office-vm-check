# office-vm-check

[English](README.md)

在 Linux 上，用**真正的 Microsoft Office** 檢查 Word、PowerPoint、Excel 檔。`office-check` 把檔案送到 Windows VM（KVM／libvirt）裡的小伺服器，用 Office 打開，回報 Office 看到的問題。

用途是檢查程式或 AI 產生的檔案（pandoc、python-docx、python-pptx、openpyxl 等）：這些工具或 LibreOffice 看起來沒問題的檔，Word 還是可能拒開或排版不同。

原檔只會被讀取，不會被改。

```bash
office-check report.docx [slides.pptx table.xlsx ...]
```

```text
== report.docx  (word, Office 16.0.20625, 9.1 s)
opened in Office: yes (28 pages)
problems: none found
fonts Office used (from the PDF): Calibri-Bold, Cambria, CambriaMath, Consolas
output: ~/office-check-results/20261210_180613_report
```

## 會回報什麼

主要是 Office 自己給的文字和數字；看排版用 Office 自己轉出的 PDF 和圖片。只截這次檢查自己的 Office 視窗：Office 跳出意外的對話框，或卡住沒反應時。

- **打得開嗎**：Office 拒開時的錯誤訊息。Word 拒開時會再試「開啟並修復」，回報修不修得好。
- **對話框**：Office 跳出的視窗，記下標題、文字和截圖，然後按取消。
- **檔案結構**：zip 和每個 XML 是否完整。
- **Word**：頁數、字數、表格／圖／公式／目錄數量；功能變數錯誤（例如「Error! Reference source not found.」）和所在頁碼。
- **PowerPoint**：投影片數、尺寸、起始編號；文字超出文字框、物件超出投影片；影片／聲音找不找得到、是否嵌入、長度。
- **Excel**：每個工作表的範圍；公式錯誤（`#DIV/0!`、`#NAME?`、`#REF!` 等）。
- **字型**：檔案要求但 Windows 沒有的字型，以及 Office 實際用到的字型（從 PDF 讀出，被換掉的看得出來）。

加上 `--slideshow`，PowerPoint 會實際放映，逐一看有影片或聲音的投影片，什麼都不按：在 2 秒、5 秒、最長影片長度再加 3 秒時，回報每支影片的狀態和播放位置（會不會自己開始、會不會重複），並擷取螢幕畫面（`slideshow/slide_NNN_T.Ts.png`；應該同步的影片，從畫面看是否同步）。

看不到的：其他動畫、需要人判斷的版面美醜（請看 PNG）。

每個檔一個資料夾：`summary.txt`（簡短結論，也會印在螢幕上）、`report.json`（全部結果）、`output.pdf`（Office 排版的 PDF）、`slides/slide_NNN.png`（PowerPoint 畫的每張投影片）、`pages/page-N.png`（Word／Excel 每一頁）、`dialog_N.png`（Office 跳出的對話框）、`pdf_fonts.txt`（Office 用到的字型）。

結束代碼：`0` 沒問題、`1` 有問題、`2` 沒辦法檢查。選項：`--update-fields`（Word 先更新功能變數和目錄，等於按 F9）、`--no-png`（只要 PDF）、`-o 資料夾`、`--keep-vm-on`。

## VM 可能有別人在用，所以開關機很小心

| 開始時 VM 的狀態 | office-check 怎麼做 | 檢查完 |
| --- | --- | --- |
| 開著 | 直接用 | 不關（不是它開的） |
| 關著或當機 | 開機 | 沒人用就關 |
| 正在關機 | 等它關好再開機 | 同上 |
| 暫停 | 恢復執行 | 不關（不是它開的） |

「沒人用」是指檢查完的那一刻：沒有人開著 VM 的畫面（virt-manager 主控台、virt-viewer）；`busy_programs` 裡列的程式都沒在跑；沒有其他 `office-check` 在排隊（最後一個負責關機，所以連續檢查只開一次機）。檢查途中有人開始用 VM，VM 就交給那個人，之後的檢查也不會關它。`--keep-vm-on` 也一樣。

在 VM 裡，每次檢查開自己的 Word／Excel，只處理這個程式的對話框。PowerPoint 只能開一個：如果已經開著，檢查不會用它，會請你先關掉（結束代碼 2）。只有對話框確定在最前面時才按 Esc。

好幾個終端機或 AI 同時要檢查時，會排隊一個一個來。

## 架構

```text
[Linux]  office-check ── HTTP 8766 + Token ──▶ [Windows VM]
                                                  office_check_server.py（在登入後的桌面上跑）
                                                    └─ COM ─▶ Word / PowerPoint / Excel
         install-to-vm ── qemu-guest-agent ──▶ 安裝、更新、重新啟動
```

- 叫 Office 需要已登入的桌面，所以伺服器由排程工作 `Office_Check_Server` 在桌面使用者登入時啟動（一般權限），不是背景服務。
- 檔案以唯讀、強制關閉巨集、不跳警告的方式開啟；一次一個檔。
- 超過 240 秒沒反應時截下這次的 Office 視窗，只結束這次開的 Office 程序。
- VM 裡的工作資料夾 `C:\office-check\jobs` 只留 7 天。

## 需求

- **Linux**：libvirt 和 `virsh`（使用者在 `libvirt` 群組）、Python 3.9 以上、`poppler-utils`（`pdftoppm`、`pdffonts`）。
- **Windows VM**：
  - Windows 10 或 11，裝好 QEMU guest agent（virtio-win guest tools 裡有）。
  - 開機自動登入桌面。
  - Python 3.11 以上，安裝給所有使用者（Python 安裝程式裡選 Customize installation → Install Python for all users；`install-to-vm` 以 SYSTEM 身分執行，找不到只裝給單一使用者的 Python）。測試用 3.12。安裝程式會另建 venv，裝 `pywin32`、`Pillow`（需要網路）。
  - Microsoft Office 桌面版，已安裝並啟用（測試用 Microsoft 365 Apps 16.0）。
  - 主機連得到 VM（libvirt 預設的 NAT 網路就可以）。

Windows 和 Office 的授權要自己準備。本專案與 Microsoft 無關。

## 安裝

```bash
git clone <這個 repo> && cd office-vm-check
linux/install-to-vm --vm 你的VM名稱            # 名稱用 `virsh list --all` 查
mkdir -p ~/.local/bin && ln -s "$PWD/linux/office-check" ~/.local/bin/office-check
```

如果 `~/.local/bin` 不在 `PATH` 裡，就直接用路徑執行 `linux/office-check`。

`install-to-vm` 透過 guest agent 操作 VM，不需要 SSH 或密碼；可以重複執行來更新伺服器，venv 和 Token 會保留。它會設定：

- **VM 裡**：`C:\office-check\{app,venv,jobs,logs,token.txt}`、排程工作，以及只開放給同網段的 TCP 8766 防火牆規則。
- **Linux**：`~/.config/office-vm-check/config.ini`，以及 Token `~/.config/office-vm-check/token`（權限 600）。

VM 還原到安裝之前的快照後，要再跑一次 `install-to-vm`。

## 設定

設定檔是 `~/.config/office-vm-check/config.ini`，由 `install-to-vm` 寫入，格式見 [config.example.ini](config.example.ini)。同名的環境變數優先於設定檔。

| 設定 | 環境變數 | 預設 |
| --- | --- | --- |
| `[vm] name`：VM 的 libvirt 名稱 | `OFFICE_CHECK_VM` | 必填 |
| `[vm] connect`：libvirt URI | `OFFICE_CHECK_CONNECT` | `qemu:///system` |
| `[vm] ip`：VM 的位址 | `OFFICE_CHECK_IP` | 問 libvirt |
| `[vm] busy_programs`：代表有人在用 VM 的程式 | `OFFICE_CHECK_BUSY_PROGRAMS` | 無 |
| `[output] dir`：結果放哪裡 | `OFFICE_CHECK_OUT` | `~/office-check-results` |

`install-to-vm --vm --connect --ip --out --busy-programs` 會把這些存進設定檔。

## 字型

多數語言的 Windows 缺少文件常用的東亞字型，例如英文版 Windows 沒有標楷體、新細明體。這時 Office 會換字型，`office-check` 會回報。字型是 Windows 選用功能，需要連網，每種要幾分鐘。在 VM 裡用系統管理員 PowerShell 安裝：

```powershell
Add-WindowsCapability -Online -Name 'Language.Fonts.Hant~~~und-HANT~0.0.1.0'  # 繁體中文
Add-WindowsCapability -Online -Name 'Language.Fonts.Hans~~~und-HANS~0.0.1.0'  # 簡體中文
Add-WindowsCapability -Online -Name 'Language.Fonts.Jpan~~~und-JPAN~0.0.1.0'  # 日文
```

「缺字型」的檢查用常見中英文字型名稱對照，少見的名稱可能誤報；以 `pdf_fonts.txt` 為準。

## 安全

- 伺服器在 VM 裡聽 TCP 8766，只開放給同網段，每次檢查都要 Token。不要把這個埠轉出主機。
- 檔案會複製進 VM，以唯讀、關巨集的方式開，但終究是 Office 在開：只檢查你自己也會打開的檔。
- 不要分享 VM 映像檔或快照：裡面有 Windows、Office 的啟用和登入資訊，還有 Token。

## 授權

[MIT](LICENSE)
