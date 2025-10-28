# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 项目概述

这是一个基于 Spring Boot 3.5.7 的 Java 后端服务,用于实现 **Univer 文档格式的导入导出功能**。项目使用 Apache POI 库解析 Microsoft Office 文档(主要是 .docx),并将其转换为 Univer IDocumentData 协议格式。

- **语言版本**: Java 17
- **构建工具**: Gradle
- **核心框架**: Spring Boot 3.5.7
- **主要依赖**: Apache POI 5.4.0, Lombok

## 常用命令

### 构建和运行

```bash
# 构建项目
./gradlew build

# 运行应用
./gradlew bootRun

# 清理构建产物
./gradlew clean

# 只编译不运行测试
./gradlew build -x test
```

### 测试

```bash
# 运行所有测试
./gradlew test

# 运行单个测试类
./gradlew test --tests com.univer.pro.ProApplicationTests

# 运行测试并生成报告
./gradlew test jacocoTestReport
```

### 打包

```bash
# 打包为可执行 JAR
./gradlew bootJar

# 输出位置: build/libs/pro-0.0.1-SNAPSHOT.jar
```

## 核心架构

### 1. 文档转换流程

项目的核心功能是将 Microsoft Word 文档(.docx)转换为 Univer 的 IDocumentData 格式:

```
DOCX 文件 → Apache POI 解析 → DocxToUniverConverter → IDocumentData JSON
```

**关键组件**:
- `DocxToUniverConverter`: 核心转换器,负责将 DOCX 文档转换为 IDocumentData
- `IDocumentData`: 定义了完整的 Univer 文档数据结构

### 2. Univer 数据模型

Univer IDocumentData 使用特殊的数据流(dataStream)表示文档内容,其中包含特殊控制字符:

- `\r` (0x0D): 段落结束符
- `\n` (0x0A): 分节符(section break)
- `\x1A`: 表格开始
- `\x1B`: 表格行开始
- `\x1C`: 表格单元格开始
- `\x1D`: 表格单元格结束
- `\x1E`: 表格行结束
- `\x1F`: 表格结束

**关键索引规则**:
- `Paragraph.startIndex` 必须指向 dataStream 中的段落结束符 `\r` 位置
- `SectionBreak.startIndex` 必须指向 dataStream 中的分节符 `\n` 位置
- `Table.startIndex/endIndex` 标记表格在 dataStream 中的范围

### 3. 支持的文档元素

转换器支持以下 DOCX 元素:

**文本样式** (`TextStyle`):
- 字体: fontFamily (ff), fontSize (fs)
- 文字效果: bold (bl), italic (it)
- 文字装饰: underline (ul), strikethrough (st)
- 颜色: 前景色 (cl), 背景色 (bg)
- 上下标: verticalAlign (va)

**段落样式** (`ParagraphStyle`):
- 对齐方式: horizontalAlign
- 间距: lineSpacing, spaceAbove, spaceBelow
- 缩进: indentStart, indentEnd, indentFirstLine, hanging
- 制表位: tabStops
- 分页控制: keepLines, keepNext, widowControl

**表格元素** (`Table`):
- 表格列宽: tableColumns
- 表格行属性: trHeight, cantSplit, isFirstRow
- 单元格属性: rowSpan, columnSpan, backgroundColor, borders, margin, vAlign

**列表**: 支持有序列表和无序列表,包含多级嵌套

**页眉页脚**: headers 和 footers,使用与主体相同的 DocumentBody 结构

### 4. 单位转换

项目中涉及多种单位转换:
- **Twips to Pixels**: `TWIPS_TO_PIXEL = 96.0 / 1440.0`
- POI 使用 Twips (缇)作为基本单位
- Univer 使用磅(Point)和像素(Pixel)

### 5. 软换行处理

DocxToUniverConverter 的重要特性之一是处理 Word 中的软换行(Shift+Enter):
- Word 中的 `\n` (软换行)被转换为 Univer 中的段落 `\r`
- 确保每个软换行都成为独立的段落,保持文档结构一致性

## 代码组织

```
com.univer.pro/
├── ProApplication.java           # Spring Boot 主入口
├── controller/
│   └── UniverProController.java  # REST API 控制器(待实现)
└── util/
    ├── DocxToUniverConverter.java  # DOCX → IDocumentData 转换器
    └── IDocumentData.java          # Univer 文档数据模型定义
```

## 开发注意事项

### 1. 处理 Apache POI 的类型系统

Apache POI 的 XML Beans 返回的对象类型不统一,需要使用辅助方法处理:
- `toDouble(Object)`: 安全转换各种数值类型
- `isOn(CTOnOff)`: 判断 On/Off 开关状态
- `normalizeColor(Object)`: 规范化颜色值

### 2. 索引位置的正确性

转换过程中最关键的是确保索引位置正确:
- 段落的 `startIndex` 必须指向其对应的 `\r` 字符位置
- 分节符的 `startIndex` 必须指向其对应的 `\n` 字符位置
- 表格和单元格的 `startIndex/endIndex` 必须包含特殊控制字符

### 3. 默认值和空值处理

使用 `@JsonInclude(JsonInclude.Include.NON_NULL)` 注解确保:
- 只序列化非空字段
- 减少 JSON 输出大小
- 符合 Univer 前端的预期格式

### 4. 日志记录

使用 Lombok 的 `@Slf4j` 进行日志记录:
- 转换成功时记录文档统计信息(段落数、分节符数、文本长度)
- 有助于调试和监控转换过程

## 扩展开发

### 添加新的导出格式

如需支持其他文档格式(如 XLSX、PPTX):
1. 在 `util` 包中创建新的转换器(如 `XlsxToUniverConverter`)
2. 实现从目标格式到 `IDocumentData` 或对应数据模型的转换
3. 在 `UniverProController` 中添加相应的 REST API 端点

### 添加新的文档元素支持

如需支持 Univer 的新特性(如绘图对象、自定义块):
1. 在 `IDocumentData` 中添加对应的数据结构
2. 在 `DocxToUniverConverter` 中实现解析逻辑
3. 确保特殊字符和索引位置正确处理

### REST API 实现

当前 `UniverProController` 仅有框架,实现导出 API 时建议:
1. 接收文件上传(MultipartFile)
2. 调用 `DocxToUniverConverter.convert(inputStream)`
3. 将 `IDocumentData` 序列化为 JSON 返回
4. 添加适当的异常处理和错误响应
