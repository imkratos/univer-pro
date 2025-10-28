# Univer Pro - Word 文档转换服务

> 🤖 **AI-Driven Project** | 本项目完全由 AI (Claude Code) 驱动开发
>
> 此项目从架构设计、代码实现到文档编写，均由 Anthropic Claude AI 自主完成。

## 📖 项目简介

Univer Pro 是一个基于 Spring Boot 的后端服务，专门用于将 Microsoft Word 文档（.docx）转换为 Univer 文档格式（IDocumentData）。该服务通过 RESTful API 提供文档上传和转换功能，支持丰富的文档元素包括文本样式、段落格式、表格、列表等。

## ✨ 功能特性

### 核心功能

- ✅ **Word 文档上传**：支持 `.docx` 格式文件上传
- ✅ **格式转换**：将 Word 文档转换为 Univer IDocumentData JSON 格式
- ✅ **RESTful API**：提供标准的 HTTP API 接口

### 支持的文档元素

#### 文本样式
- 字体族（fontFamily）和字体大小（fontSize）
- 粗体（bold）、斜体（italic）
- 下划线（underline）、删除线（strikethrough）
- 文字颜色和背景色
- 上标和下标

#### 段落样式
- 对齐方式（左对齐、居中、右对齐、两端对齐）
- 行间距、段前间距、段后间距
- 首行缩进、左缩进、右缩进、悬挂缩进
- 制表位
- 分页控制（段落内分页、与下段同页、孤行控制）

#### 表格
- 表格列宽定义
- 表格行属性（行高、是否可跨页、是否为首行）
- 单元格属性：
  - 跨行和跨列合并
  - 单元格背景色
  - 单元格边框（上下左右）
  - 单元格边距
  - 垂直对齐方式

#### 列表
- 有序列表（支持多级嵌套）
- 无序列表（项目符号）

#### 页眉页脚
- 支持页眉和页脚内容
- 使用与主体相同的 DocumentBody 结构

## 🛠 技术栈

- **Java**: 17
- **Spring Boot**: 3.5.7
- **Apache POI**: 5.4.0（用于解析 Microsoft Office 文档）
- **Lombok**: 简化 Java 代码
- **Gradle**: 8.14（构建工具）
- **Jackson**: JSON 序列化/反序列化

## 🚀 快速开始

### 环境要求

- Java 17 或更高版本
- Gradle 8.x（或使用项目自带的 Gradle Wrapper）

### 安装和运行

1. **克隆项目**
   ```bash
   git clone <repository-url>
   cd univer-pro
   ```

2. **构建项目**
   ```bash
   ./gradlew build
   ```

3. **运行应用**
   ```bash
   ./gradlew bootRun
   ```

4. **验证服务**
   ```bash
   # 服务默认运行在 http://localhost:8080
   curl http://localhost:8080/actuator/health
   ```

## 📡 API 文档

### 上传并转换 Word 文档

**端点**: `POST /univer/import`

**请求格式**: `multipart/form-data`

**请求参数**:
| 参数名 | 类型 | 必填 | 描述 |
|--------|------|------|------|
| file   | File | 是   | Word 文档文件（.docx 格式） |

**成功响应**: `200 OK`

```json
{
  "id": "550e8400-e29b-41d4-a716-446655440000",
  "title": "示例文档",
  "rev": 1,
  "locale": "zhCN",
  "body": {
    "dataStream": "文档内容...\r\n",
    "textRuns": [...],
    "paragraphs": [...],
    "tables": [...],
    "sectionBreaks": [...]
  },
  "documentStyle": {
    "pageSize": {
      "width": 595.0,
      "height": 842.0
    },
    "marginTop": 72.0,
    "marginBottom": 72.0,
    ...
  },
  ...
}
```

**错误响应**:

- `400 Bad Request`: 文件为空或格式不支持
  ```json
  {
    "error": "仅支持 .docx 格式的 Word 文档",
    "timestamp": 1234567890123
  }
  ```

- `500 Internal Server Error`: 文件读取或转换失败
  ```json
  {
    "error": "文档转换失败: ...",
    "timestamp": 1234567890123
  }
  ```

### 使用示例

#### 使用 cURL
```bash
curl -X POST http://localhost:8080/univer/import \
  -F "file=@/path/to/document.docx" \
  -o output.json
```

#### 使用 Postman
1. 选择 `POST` 方法
2. URL: `http://localhost:8080/univer/import`
3. Body 选择 `form-data`
4. 添加 key 为 `file`，类型选择 `File`
5. 选择你的 `.docx` 文件
6. 发送请求

#### 使用 JavaScript (fetch)
```javascript
const formData = new FormData();
formData.append('file', fileInput.files[0]);

fetch('http://localhost:8080/univer/import', {
  method: 'POST',
  body: formData
})
  .then(response => response.json())
  .then(data => console.log(data))
  .catch(error => console.error('Error:', error));
```

## 📁 项目结构

```
univer-pro/
├── src/
│   └── main/
│       ├── java/
│       │   └── com/univer/pro/
│       │       ├── ProApplication.java           # Spring Boot 主入口
│       │       ├── controller/
│       │       │   └── UniverProController.java  # REST API 控制器
│       │       └── util/
│       │           ├── DocxToUniverConverter.java # DOCX → IDocumentData 转换器
│       │           └── IDocumentData.java         # Univer 文档数据模型
│       └── resources/
│           └── application.properties             # 应用配置
├── build.gradle                                   # Gradle 构建配置
├── CLAUDE.md                                      # Claude Code 项目指导文档
└── README.md                                      # 本文件
```

## 🔧 开发指南

### 构建命令

```bash
# 完整构建（包含测试）
./gradlew build

# 仅编译（跳过测试）
./gradlew build -x test

# 清理构建产物
./gradlew clean

# 运行测试
./gradlew test

# 打包为可执行 JAR
./gradlew bootJar
```

### Univer 数据模型

Univer 使用特殊的 `dataStream` 格式表示文档内容，其中包含特殊控制字符：

| 字符 | 十六进制 | 含义 |
|------|----------|------|
| `\r` | 0x0D | 段落结束符 |
| `\n` | 0x0A | 分节符（section break） |
| `\x1A` | 0x1A | 表格开始 |
| `\x1B` | 0x1B | 表格行开始 |
| `\x1C` | 0x1C | 表格单元格开始 |
| `\x1D` | 0x1D | 表格单元格结束 |
| `\x1E` | 0x1E | 表格行结束 |
| `\x1F` | 0x1F | 表格结束 |

**关键索引规则**:
- `Paragraph.startIndex` 必须指向 `dataStream` 中的段落结束符 `\r` 位置
- `SectionBreak.startIndex` 必须指向 `dataStream` 中的分节符 `\n` 位置
- `Table.startIndex/endIndex` 标记表格在 `dataStream` 中的范围

### 单位转换

项目中涉及多种单位转换：
- **Twips → Pixels**: `TWIPS_TO_PIXEL = 96.0 / 1440.0`
- POI 使用 Twips (缇) 作为基本单位
- Univer 使用磅 (Point) 和像素 (Pixel)

### 扩展开发

#### 添加新的导出格式

如需支持其他文档格式（如 XLSX、PPTX）：
1. 在 `util` 包中创建新的转换器（如 `XlsxToUniverConverter`）
2. 实现从目标格式到对应数据模型的转换
3. 在 `UniverProController` 中添加相应的 REST API 端点

#### 添加新的文档元素支持

如需支持 Univer 的新特性（如绘图对象、自定义块）：
1. 在 `IDocumentData` 中添加对应的数据结构
2. 在 `DocxToUniverConverter` 中实现解析逻辑
3. 确保特殊字符和索引位置正确处理

## 📝 开发日志

### 核心功能实现
- ✅ DocxToUniverConverter：完整的 DOCX 到 IDocumentData 转换器
- ✅ 支持文本样式、段落格式、表格、列表
- ✅ 处理软换行（Word 中的 Shift+Enter）
- ✅ 正确处理 Univer 数据流和索引位置
- ✅ REST API：文件上传和转换接口
- ✅ 完整的错误处理和日志记录

### 技术亮点
- 使用 Apache POI 5.4.0 解析 DOCX 文档
- 实现复杂的类型转换（处理 POI 的 XML Beans）
- 正确处理 Univer 特殊字符和索引规则
- 符合 Spring Boot 最佳实践

## 📄 许可证

本项目采用 MIT 许可证。详见 LICENSE 文件。

## 🙏 致谢

- **Anthropic Claude**: 提供强大的 AI 能力
- **Apache POI**: 提供 Microsoft Office 文档解析能力
- **Spring Boot**: 提供优秀的 Web 框架
- **Univer**: 提供现代化的文档格式规范

---

**Made with ❤️ by AI (Claude Code)**
