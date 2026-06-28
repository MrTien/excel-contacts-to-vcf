# ExcelContactsToVCF

## 中文说明

ExcelContactsToVCF 是一个 Windows 小工具，可以把 Excel 通讯录转换成 iPhone 可导入的 `contacts.vcf` 文件。

### Windows 用户最快使用方式

1. 下载 `dist/ExcelContactsToVCF.exe`，或在 GitHub Release 页面下载 `ExcelContactsToVCF.exe`。
2. 双击运行。
3. 可以先点击“下载模板表”，生成标准 Excel 模板。
4. 在模板第一个工作表“通讯录”中填写联系人。
5. 选择或拖入 Excel 文件，点击“开始转换”。
6. 把生成的 `contacts.vcf` 发到 iPhone，并在 iPhone 上打开导入联系人。

### Excel 格式要求

第一行必须保留这三个表头：

```text
姓名
移动电话
公司
```

即使使用英文界面，也不要修改模板表头。工具会读取第一个工作表。

### 功能

- 支持 `.xlsx`，不需要安装 Microsoft Excel。
- 支持 `.xls`，但需要本机安装 Microsoft Excel。
- 支持中文和 English 界面。
- 支持下载标准模板表。
- 手机号列支持文本和数字格式，会尽量避免科学计数法。
- 输出一个总的 `.vcf` 文件，方便一次性导入 iPhone。

### 隐私

工具只在本机运行，不联网，不上传通讯录，不显示联系人姓名、手机号或公司明细。

### 安全提示

这个 EXE 暂未代码签名。Windows 可能提示“未知发布者”或要求确认运行，这是未签名小工具的正常现象。

## English

ExcelContactsToVCF is a small Windows tool that converts an Excel contact list into a `contacts.vcf` file that can be imported on iPhone.

### Fastest Way for Windows Users

1. Download `dist/ExcelContactsToVCF.exe`, or download `ExcelContactsToVCF.exe` from GitHub Releases.
2. Double-click the EXE.
3. Optionally click "Download template" to create a standard Excel template.
4. Fill contacts in the first worksheet.
5. Choose or drag in the Excel file, then click "Convert".
6. Send the generated `contacts.vcf` to your iPhone and open it to import contacts.

### Excel Format

The first row must keep these three Chinese headers:

```text
姓名
移动电话
公司
```

Do not rename the template headers, even when using the English UI. The tool reads the first worksheet.

### Features

- Supports `.xlsx` without requiring Microsoft Excel.
- Supports `.xls` if Microsoft Excel is installed.
- Chinese and English UI.
- Built-in template generator.
- Accepts phone numbers stored as text or numbers.
- Generates one `.vcf` file for bulk iPhone import.

### Privacy

The tool runs locally only. It does not connect to the network, upload contacts, or show contact names, phone numbers, or company details.

### Security Note

The EXE is currently unsigned. Windows may show an "Unknown publisher" warning, which is expected for an unsigned utility.

## Build from Source

Run this on Windows:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\build.ps1
```

The build script uses Windows IExpress and writes `dist\ExcelContactsToVCF.exe`.
