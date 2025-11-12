# XMind 测试用例转换工具

这个工具用于将 XMind 思维导图格式的测试用例转换为禅道可导入的 CSV 格式。

## 安装依赖

```bash
pip install -r requirements.txt
```

## 使用方法

1. 基本用法（默认处理当前目录下的 "登录.xmind" 文件）：
```bash
python cursor_x2c02.py
```

2. 指定输入文件：
```bash
python cursor_x2c02.py 测试文件.xmind
```

3. 指定输入文件和输出文件名：
```bash
python cursor_x2c02.py 测试文件.xmind -o 输出文件名
```

4. 查看帮助信息：
```bash
python cursor_x2c02.py --help
```

## 输出说明

程序会生成一个 CSV 文件，文件名格式为：`{输出文件名}_{时间戳}.csv`
该文件可以直接用 Excel 打开，并且可以导入到禅道系统中。 