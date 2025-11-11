# 元宝问答自动工具

一个强大的自动化工具，可批量从Excel读取问题，自动访问元宝问答系统获取回答，并自动截图保存，最终将问题、回答和截图导出到Excel文件中。

## 功能特点

- 📋 **Excel 问题读取** - 自动读取Excel文件中的问题列表
- 🌐 **浏览器自动化** - 使用Playwright精准控制浏览器操作
- 🔄 **智能回答检测** - 基于发送按钮状态和内容变化双重判定回答完成
- 📸 **自动截图保存** - 自动为每个问题-回答对进行完整截图
- 📊 **富媒体Excel导出** - 将问题、回答和图片直接嵌入到Excel中
- ⏱️ **智能延时控制** - 支持固定间隔和随机延时，避免访问过于频繁
- 📈 **进度条显示** - 使用tqdm实时显示处理进度
- 📁 **日期分类存储** - 截图按日期组织存放在images目录中

## 安装环境

### 1. 安装Python依赖

```bash
pip install -r requirements.txt
```

### 2. 安装Playwright浏览器

```bash
playwright install
```

## 使用方法

### 基本使用

```bash
python main.py --input sample_questions.xlsx --interval 10
```

### 常用参数

```bash
# 基本使用
python main.py --input 问题列表.xlsx

# 指定输出文件
python main.py --input 问题列表.xlsx --output 回答结果.xlsx

# 设置请求间隔
python main.py --input 问题列表.xlsx --interval 5

# 关闭随机延时
python main.py --input 问题列表.xlsx --no-random-delay

```

## 参数说明

- `--input` : 输入Excel文件路径（必需）
- `--output` : 输出结果Excel文件路径（可选，默认生成带时间戳的文件名）
- `--interval` : 两次请求之间的基础间隔时间（秒），默认3秒
- `--no-random-delay` : 关闭随机延时，使用固定间隔

## 使用流程

1. 准备好包含问题的Excel文件
2. 运行程序，浏览器会自动打开元宝网站
3. 在浏览器中手动完成登录操作（扫码或账号密码）
4. 登录成功后，在命令行中按Enter键继续
5. 程序会自动逐条发送问题并获取回答
6. 每个回答会自动截图并按日期保存在images目录
7. 所有问题处理完成后，结果会自动导出到Excel文件
8. 程序会提示按Enter键关闭浏览器并退出

## 工作原理

1. **问题读取** - 自动读取Excel第一列作为问题列表
2. **登录处理** - 打开浏览器并引导用户登录
3. **智能提问** - 通过Quill编辑器API注入问题文本
4. **回答检测** - 使用双重判定机制：
   - 监控发送按钮的SVG图标状态变化
   - 监控回答区域内容稳定状态
5. **自动截图** - 对完整页面进行截图并安全命名
6. **富媒体导出** - 将问题、回答和图片嵌入到Excel中

## 文件说明

- `main.py` : 主程序文件
- `requirements.txt` : 项目依赖列表
- `sample_questions.xlsx` : 示例问题文件
- `images/` : 自动创建的截图存储目录

## 注意事项

1. 请确保您有元宝网站的访问权限
2. 当前版本固定使用 https://yuanbao.tencent.com/
3. 程序需要用户手动登录，登录后按Enter继续
4. 每个问题都会生成截图，按日期分类存储
5. 建议合理设置请求间隔，避免对服务器造成压力
6. 如遇回答未正确捕获，可能需要调整代码中的选择器

## 技术栈

- Python 3.7+
- pandas - 数据处理和Excel读写
- Playwright - 浏览器自动化
- openpyxl - 支持图片嵌入的Excel操作
- tqdm - 进度条显示
- argparse - 命令行参数解析

## 版权声明

本工具仅供内部学习和研究使用，请遵守相关网站的使用条款和法律法规。