# medisplit — 工资表打印格式批量调整 + 医保拆分工具

基于 WPS/Excel COM(xlwings)的工资表批量处理工具,由 XForm 打印排版工具(zhanglihui 2025-05-21 win32com-wps 版)衍生,**原始功能全部保留**,新增「医保拆分」选项。

## 功能

### 原有功能(打印格式批量调整)
- 拖拽/添加多个 .xls / .xlsx 工资表,批量处理
- 删除列(模式1直接删 / 模式2无值则删)
- 清空签名行、表格美化(外框加粗、列头加粗、字号行高)
- 页边距、打印标题行、缩放设置
- 第一/二行合并、文本替换
- 金额精度检查(超两位小数弹窗确认四舍五入)
- 智能命名保存:`{单位名}{年月}工资表.xlsx`

### 新增:医保拆分(勾选项,默认启用)
- **公式先转数值**:处理前把全表公式单元格换成实际计算值(两位小数四舍五入),消除公式影响
- 把「医疗-单位」拆为 **「医疗-单位基本」+「医疗-单位长护」**:
  - 长护 = 医保基数 × 长护比例(界面可调,**默认 0.1%**),四舍五入到分
  - 基本 = 原值 − 长护(两数之和恒等于原值)
- 表头变为:`医疗`(合并跨3列)→ `单位基本 | 单位长护 | 个人`
- 合计行同步重算;右侧列、合并单元格、公式引用随插列自动平移
- 定位为动态识别(精确匹配 + 单位/个人结构校验),兼容口腔医院、吉林大学A等不同列布局
- 基数缺失的行长护按 0.00 处理并在日志提示
- 「医疗-单位」为 0 的行两列各记 0.00(不按基数单独计长护,避免基本列出现负数)
- 找不到「制表人」行的表格(尾部说明/签字行结构特殊)也能正常处理,只跳过签名行相关修饰

## 一键运行(Windows,傻瓜式安装)

1. 把本项目文件夹放到 Windows 电脑(装有 WPS 或 MS Excel)
2. 右键 `uv-run.ps1` → **"使用 PowerShell 运行"**
   - 首次运行自动安装 uv、创建 .venv、从清华镜像装齐依赖,然后启动程序
3. 拖入工资表 → 点「开始处理」即可(医保拆分默认勾选,比例可改)

若提示禁止运行脚本:

```powershell
Unblock-File .\uv-run.ps1     # 方案A(推荐):单独解禁这一个脚本,去掉"网络下载"标记
powershell -ExecutionPolicy Bypass -File .\uv-run.ps1     # 方案B:仅本次绕过
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser   # 方案C:永久放行当前用户的本地脚本
```

手动命令行方式:

```powershell
cd medisplit
uv sync
uv run .\XFormz_zlh_v7.py
```

## 安装步骤(手动)

1. 安装 uv:<https://uv.doczh.com/getting-started/installation/>
2. `uv sync`(依赖:xlwings、tkinterdnd2、pywin32(仅Windows)、openpyxl)
3. `uv run .\XFormz_zlh_v7.py`

## 项目结构

```
medisplit/
├── XFormz_zlh_v7.py      # 主程序(tkinter GUI,原始功能 + 医保拆分选项)
├── medisplit_core.py     # 医保拆分纯逻辑(列定位/Decimal 计算,可跨平台测试)
├── test/
│   └── test_medisplit_core.py   # 18 个单元测试(两种真实表布局 fixture)
├── docs/方案.md          # 设计方案与专家核查结论
├── uv-run.ps1            # Windows 一键运行(自动装 uv + 依赖)
├── pyproject.toml        # uv 配置(清华镜像)
├── requirements.txt      # 依赖清单(备份用)
└── xform_config.json     # 运行后自动生成的界面配置持久化
```

## 开发/测试

```bash
uv sync          # 含 dev 组(pytest);WSL/Linux 上 pywin32 自动跳过
uv run pytest    # 纯逻辑单元测试,无需 Windows/WPS
```

COM/xlwings 相关逻辑只能在 Windows 上运行验证;`medisplit_core.py` 的定位与计算逻辑已由单测覆盖。
