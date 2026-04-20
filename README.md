# ClassRosterCalculator

課後照顧班簽到表統計工具 — 讀取 Word (.docx) 簽到簿，自動彙算每位教師的上班/下班節數與應核發金額。

## 系統需求

- [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0)（開發 / 建置用）
- Windows 作業系統（WPF 僅支援 Windows）
- **使用者端**不需安裝 .NET（打包後為獨立執行檔）

## 快速開始

### 1. 取得原始碼

```bash
git clone https://github.com/lihcCPC/ClassRosterCalculator.git
cd ClassRosterCalculator
```

### 2. 還原套件 & 建置

```bash
dotnet restore
dotnet build
```

### 3. 執行程式

```bash
dotnet run
```

或直接執行編譯後的 exe：

```bash
.\bin\Debug\net10.0-windows\ClassRosterCalculator.exe
```

## 打包發布（給別人使用）

打包後會產生獨立執行檔，對方電腦 **不需要安裝 .NET**，解壓後直接雙擊 exe 即可使用。

### 一鍵打包（推薦）

在專案目錄執行 PowerShell 腳本：

```powershell
.\publish.ps1
```

> 如果遇到執行原則限制，請先執行：
> ```powershell
> Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
> ```

打包完成後，ZIP 檔案位於 `publish\ClassRosterCalculator-win-x64.zip`，直接傳給朋友即可。

### 手動打包

```bash
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -o publish/win-x64
```

## 使用方式

1. 啟動程式後，功能下拉選單預設為「課照班簽到表統計」。
2. 點擊 **選擇檔案** 按鈕，選取課後照顧班簽到簿的 `.docx` 檔案。
3. 在 **上班節數單價** 與 **下班節數單價** 欄位輸入金額（整數，單位：元）。
4. 點擊 **開始計算**，程式會解析文件中所有簽到表，並在下方 DataGrid 顯示結果。

## 支援的文件格式

程式會讀取 Word 文件中所有表格，每張表格須符合以下欄位格式：

| 日期 | 星期 | 任課教師 | 簽到 | 簽退 | 核發節數 |
|------|------|----------|------|------|----------|

「核發節數」欄位支援以下格式：
- `上班:3節下班:1節`
- `上班:3節`
- `下班:1節`

## 專案結構

```
ClassRosterCalculator/
├── ClassRosterCalculator.sln        # Solution 檔
├── ClassRosterCalculator.csproj     # 專案檔 (.NET 10, WPF)
├── App.xaml / App.xaml.cs           # Application 進入點
├── MainWindow.xaml                  # UI 介面 (XAML)
├── MainWindow.xaml.cs               # 主視窗邏輯 (Code-Behind)
├── publish.ps1                      # 一鍵打包腳本
└── README.md
```

## 推送到 GitHub

如果你是第一次推送此專案到 GitHub，請按照以下步驟：

### 步驟 1：在 GitHub 網站建立新的空白 Repository

1. 前往 https://github.com/new
2. Repository name 填入 `ClassRosterCalculator`
3. **不要**勾選「Add a README file」或其他初始化選項（保持空白 repo）
4. 點擊 **Create repository**

### 步驟 2：推送本地程式碼

本專案已設定好 git remote，在專案目錄執行：

```bash
git push -u origin master
```

如果提示輸入帳號密碼，請使用 [GitHub Personal Access Token](https://github.com/settings/tokens) 作為密碼。

## 授權

MIT License
