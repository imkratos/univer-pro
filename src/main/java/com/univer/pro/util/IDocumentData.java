package com.univer.pro.util;

import com.fasterxml.jackson.annotation.JsonInclude;
import java.util.List;
import java.util.Map;
import lombok.Data;

/** Univer文档数据结构 对应前端 @univerjs/core 的 IDocumentData 接口 */
@Data
@JsonInclude(JsonInclude.Include.NON_NULL)
public class IDocumentData {

    /** 文档唯一标识 */
    private String id;

    /** 文档标题 */
    private String title;

    /** 文档版本号 */
    private Integer rev;

    /** 文档语言 */
    private String locale;

    /** 文档主体内容 */
    private DocumentBody body;

    /** 文档样式 */
    private DocumentStyle documentStyle;

    /** 页眉集合 Key: headerId (页眉ID) Value: HeaderData (页眉数据) */
    private Map<String, HeaderData> headers;

    /** 页脚集合 Key: footerId (页脚ID) Value: FooterData (页脚数据) */
    private Map<String, FooterData> footers;

    /** 文档设置 */
    private Map<String, Object> settings;

    /** 绘图对象（图片等） */
    private Map<String, Object> drawings;

    /** 绘图顺序 */
    private List<String> drawingsOrder;

    /** 外部资源 */
    private List<ResourceData> resources;

    /** 文档表格源定义 */
    private Map<String, Object> tableSource;

    /** 列表定义 */
    private Map<String, ListDefinition> lists;

    /** 文档主体内容 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class DocumentBody {
        /** 文本数据流 使用特殊字符分隔： \r - 段落结束符 \n - 换行符 \t - 制表符 */
        private String dataStream;

        /** 文本样式运行数组 */
        private List<TextRun> textRuns;

        /** 段落信息数组 */
        private List<Paragraph> paragraphs;

        /** 表格数据 */
        private List<Table> tables;

        /** 分节符 */
        private List<SectionBreak> sectionBreaks;

        /** 自定义块 */
        private List<CustomBlock> customBlocks;

        /** 自定义范围 */
        private List<CustomRange> customRanges;

        /** 自定义装饰 */
        private List<CustomDecoration> customDecorations;
    }

    /** 文本样式运行 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TextRun {
        /** 起始位置（在dataStream中的索引） */
        private Integer st;

        /** 结束位置（在dataStream中的索引） */
        private Integer ed;

        /** 文本样式 */
        private TextStyle ts;
    }

    /** 文本样式 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TextStyle {
        /** 字体名称 (font family) */
        private String ff;

        /** 字体大小 (font size) */
        private Double fs;

        /** 是否斜体 (italic) 0=false, 1=true */
        private Integer it;

        /** 是否粗体 (bold) 0=false, 1=true */
        private Integer bl;

        /** 下划线样式 (underline) */
        private TextDecoration ul;

        /** 删除线样式 (strikethrough) */
        private TextDecoration st;

        /** 文字颜色 (color) */
        private ColorStyle cl;

        /** 背景色 (background) */
        private ColorStyle bg;

        /** 上标下标 (baseline) 0 = normal, 1 = superscript, 2 = subscript */
        private Integer va;
    }

    /** 文本装饰（下划线、删除线） */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TextDecoration {
        /** 样式类型 0 = NONE, 1 = SINGLE, 2 = DOUBLE, 3 = DOTTED, etc. */
        private Integer s;

        /** 颜色 */
        private ColorStyle c;

        /** 线条样式扩展字段 */
        private Integer t;
    }

    /** 颜色样式 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class ColorStyle {
        /** RGB颜色值，例如 "#FF0000" */
        private String rgb;

        /** 主题色索引 (theme color index) */
        private Integer th;
    }

    /** 段落信息 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class Paragraph {
        /** 段落起始位置（在dataStream中的索引） */
        private Integer startIndex;

        /** 段落样式 */
        private ParagraphStyle paragraphStyle;

        /** 段落ID */
        private String paragraphId;

        /** 项目符号配置 */
        private Bullet bullet;
    }

    /** 段落样式 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class ParagraphStyle {
        /** 水平对齐方式 0 = LEFT, 1 = CENTER, 2 = RIGHT, 3 = JUSTIFIED */
        private Integer horizontalAlign;

        /** 行间距 */
        private Double lineSpacing;

        /** 段前间距 */
        private MarginData spaceAbove;

        /** 段后间距 */
        private MarginData spaceBelow;

        /** 首行缩进 */
        private MarginData indentFirstLine;

        /** 左缩进 */
        private MarginData indentStart;

        /** 右缩进 */
        private MarginData indentEnd;

        /** 悬挂缩进 */
        private MarginData hanging;

        /** 是否遵循文档网格 */
        private Integer snapToGrid;

        /** 行距规则 */
        private Integer spacingRule;

        /** 孤行控制 */
        private Integer widowControl;

        /** 制表位 */
        private List<TabStop> tabStops;

        /** 段落内文本样式 */
        private TextStyle textStyle;
    }

    /** 项目符号/编号 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class Bullet {
        /** 列表实例ID */
        private String listId;

        /** 列表定义ID */
        private String listType;

        /** 列表层级 */
        private Integer nestingLevel;

        /** 文本样式 */
        private TextStyle textStyle;
    }

    /** 制表位 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TabStop {
        private Integer alignment;
        private Double offset;
    }

    /** 表格 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class Table {
        /** 表格起始位置 */
        private Integer startIndex;

        /** 表格结束位置 */
        private Integer endIndex;

        /** 表格行数据 */
        private List<TableRow> tableRows;

        /** 表格列数据 */
        private List<TableColumn> tableColumns;
    }

    /** 表格行 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TableRow {
        /** 行单元格 */
        private List<TableCell> tableCells;

        /** 行高 */
        private TableRowSize trHeight;

        /** 是否允许跨页 */
        private Integer cantSplit;

        /** 是否为首行（表头行） */
        private Integer isFirstRow;

        /** 是否重复显示行头 */
        private Integer repeatHeaderRow;
    }

    /** 表格单元格 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TableCell {
        /** 单元格内容起始位置 */
        private Integer startIndex;

        /** 单元格内容结束位置 */
        private Integer endIndex;

        /** 跨列数 */
        private Integer columnSpan;

        /** 跨行数 */
        private Integer rowSpan;

        /** 单元格背景色 */
        private ColorStyle backgroundColor;

        /** 单元格上边框 */
        private TableCellBorder borderTop;

        /** 单元格下边框 */
        private TableCellBorder borderBottom;

        /** 单元格左边框 */
        private TableCellBorder borderLeft;

        /** 单元格右边框 */
        private TableCellBorder borderRight;

        /** 单元格宽度 */
        private WidthInTableSize size;

        /** 单元格边距 */
        private TableCellMargin margin;

        /** 单元格垂直对齐 */
        private Integer vAlign;

        public Integer getStartIndex() {
            return startIndex;
        }

        public void setStartIndex(Integer startIndex) {
            this.startIndex = startIndex;
        }

        public Integer getEndIndex() {
            return endIndex;
        }

        public void setEndIndex(Integer endIndex) {
            this.endIndex = endIndex;
        }

        public Integer getColumnSpan() {
            return columnSpan;
        }

        public void setColumnSpan(Integer columnSpan) {
            this.columnSpan = columnSpan;
        }

        public Integer getRowSpan() {
            return rowSpan;
        }

        public void setRowSpan(Integer rowSpan) {
            this.rowSpan = rowSpan;
        }

        public ColorStyle getBackgroundColor() {
            return backgroundColor;
        }

        public void setBackgroundColor(ColorStyle backgroundColor) {
            this.backgroundColor = backgroundColor;
        }

        public TableCellBorder getBorderTop() {
            return borderTop;
        }

        public void setBorderTop(TableCellBorder borderTop) {
            this.borderTop = borderTop;
        }

        public TableCellBorder getBorderBottom() {
            return borderBottom;
        }

        public void setBorderBottom(TableCellBorder borderBottom) {
            this.borderBottom = borderBottom;
        }

        public TableCellBorder getBorderLeft() {
            return borderLeft;
        }

        public void setBorderLeft(TableCellBorder borderLeft) {
            this.borderLeft = borderLeft;
        }

        public TableCellBorder getBorderRight() {
            return borderRight;
        }

        public void setBorderRight(TableCellBorder borderRight) {
            this.borderRight = borderRight;
        }

        public WidthInTableSize getSize() {
            return size;
        }

        public void setSize(WidthInTableSize size) {
            this.size = size;
        }

        public TableCellMargin getMargin() {
            return margin;
        }

        public void setMargin(TableCellMargin margin) {
            this.margin = margin;
        }

        public Integer getVAlign() {
            return vAlign;
        }

        public void setVAlign(Integer vAlign) {
            this.vAlign = vAlign;
        }
    }

    /** 分节符 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class SectionBreak {
        private Integer startIndex;
        private PageSize pageSize;
        private Double marginTop;
        private Double marginBottom;
        private Double marginLeft;
        private Double marginRight;
        private Double marginHeader;
        private Double marginFooter;
        private Double linePitch;
        private Integer gridType;
        private Integer documentFlavor;
        private Map<String, Object> renderConfig;
        private Integer useFirstPageHeaderFooter;
        private Integer useEvenPageHeaderFooter;
        private String defaultFooterId;
        private String evenPageHeaderId;
        private String evenPageFooterId;
        private String firstPageHeaderId;
    }

    /** 自定义块 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class CustomBlock {
        private Integer startIndex;
    }

    /** 自定义范围 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class CustomRange {
        private Integer startIndex;
        private Integer endIndex;
    }

    /** 自定义装饰 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class CustomDecoration {
        private Integer startIndex;
        private Integer endIndex;
        private Map<String, Object> data;
    }

    /** 文档样式 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class DocumentStyle {
        /** 页面大小 */
        private PageSize pageSize;

        /** 页边距（磅） */
        private Double marginTop;

        private Double marginBottom;
        private Double marginLeft;
        private Double marginRight;

        /** 页眉边距（磅） */
        private Double marginHeader;

        /** 页脚边距（磅） */
        private Double marginFooter;

        /** 默认制表符（像素） */
        private Double defaultTabStop;

        /** 文档风格 */
        private Integer documentFlavor;

        /** 默认文本样式 */
        private TextStyle textStyle;

        /** 渲染配置 */
        private Map<String, Object> renderConfig;
    }

    /** 页面大小 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class PageSize {
        /** 宽度（磅） */
        private Double width;

        /** 高度（磅） */
        private Double height;
    }

    /** 边距数据 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class MarginData {
        /** 边距值（磅） */
        private Double v;
    }

    /** 页眉数据 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class HeaderData {
        /** 页眉ID */
        private String headerId;

        /** 页眉内容体（结构与DocumentBody相同） */
        private DocumentBody body;
    }

    /** 页脚数据 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class FooterData {
        /** 页脚ID */
        private String footerId;

        /** 页脚内容体（结构与DocumentBody相同） */
        private DocumentBody body;
    }

    /** 资源定义 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class ResourceData {
        private String name;
        private String data;
    }

    /** 列表定义 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class ListDefinition {
        private String listType;
        private List<ListLevel> nestingLevel;
    }

    /** 列表层级定义 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class ListLevel {
        private Integer startNumber;
        private Integer glyphType;
        private Integer bulletAlignment;
        private String glyphFormat;
        private String glyphSymbol;
        private TextStyle textStyle;
        private ListParagraphProperties paragraphProperties;
    }

    /** 列表层级段落属性 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class ListParagraphProperties {
        private MarginData indentStart;
        private MarginData hanging;
    }

    /** 表格列定义 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TableColumn {
        private WidthInTableSize size;
    }

    /** 表格单元格边框 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TableCellBorder {
        private ColorStyle color;
        private NumberUnit width;
        private Integer dashStyle; // 0=SOLID, 1=DOT, 2=DASH
    }

    /** 表格单元格边距 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TableCellMargin {
        private NumberUnit start;
        private NumberUnit end;
        private NumberUnit top;
        private NumberUnit bottom;
    }

    /** 表格单元格宽度定义 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class WidthInTableSize {
        private Integer type; // 0=UNSPECIFIED, 1=SPECIFIED
        private NumberUnit width;
    }

    /** 数值单位（用于长度和宽度） */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class NumberUnit {
        private Double v; // value
        private Integer u; // unit (0=POINT, 1=LINE, 2=CHARACTER, 3=PIXEL, 4=PERCENT)
    }

    /** 表格行尺寸 */
    @Data
    @JsonInclude(JsonInclude.Include.NON_NULL)
    public static class TableRowSize {
        private NumberUnit val;
        private Integer hRule; // 0=AUTO, 1=AT_LEAST, 2=EXACT
    }
}
