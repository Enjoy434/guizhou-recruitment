# 贵州招聘信息采集

每日自动采集贵州省及各地州市最新招聘信息，写入 Excel 汇总表。

## 架构

```
Layer 1: 省级5类搜索 (人才引进/应届生/公务员/事业编/企业)
    ↓
Layer 2: 9个地州市搜索 (贵阳/遵义/毕节/铜仁/六盘水/安顺/黔东南/黔南/黔西南)
    ↓
Layer 3: 习水专项 (综合/教师医疗/人才引进/企业/鸿途/163贵州)
    ↓
Layer 4: 公众号原文追踪 (从网页提取mp.weixin.qq.com链接 → 提取官方原文)
    ↓
    验证 → 去重 → 入库 Excel
```

## 文件说明

```
guizhou_recruitment.py   # 主脚本 v3.3
run_daily.bat            # Windows 定时任务入口 (每天 18:00)
贵州招聘信息汇总.xlsx     # 输出数据 (自动生成)
search_temp/             # 搜索缓存 (自动生成)
```

## 安装使用

### 1. 安装依赖

```bash
pip install openpyxl
```

### 2. 配置 Tavily API Key

```bash
tvly login --api-key tvly-YOUR_API_KEY
```

注册地址: https://tavily.com

### 3. 运行

```bash
# 手动运行
python guizhou_recruitment.py

# 定时任务
run_daily.bat
```

### 4. Windows 定时任务

```powershell
schtasks /create /tn "贵州招聘采集" /tr "C:\path\to\run_daily.bat" /sc daily /st 18:00
```

## 输出

Excel 文件包含以下字段：
- 序号、类别、企业/考试名称、工作/考试地点
- 开始时间、结束时间、来源链接、采集时间

## 筛查规则

自动过滤以下非招聘内容：
- 面试公告/成绩、体检公告/结果
- 拟聘用公示、录用公示、成绩公示
- 资格审查合格名单、考察公告
- 考前温馨提示、笔试考前提示
