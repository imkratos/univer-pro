package com.univer.pro.util;

import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.math.BigInteger;
import java.util.*;
import lombok.extern.slf4j.Slf4j;
import org.apache.poi.xwpf.usermodel.*;
import org.apache.xmlbeans.SimpleValue;
import org.openxmlformats.schemas.officeDocument.x2006.sharedTypes.STVerticalAlignRun;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;

/**
 * Docx文档转Univer IDocumentData协议转换器
 *
 * <p>功能： - 解析docx文档（使用Apache POI） - 转换为Univer IDocumentData格式 - 支持文本、段落、样式、表格等元素
 *
 * @author alex
 */
@Slf4j
public class DocxToUniverConverter {

    private static final double TWIPS_TO_PIXEL = 96.0 / 1440.0;

    // Univer dataStream 特殊字符常量（遵循 Univer 数据模型定义）
    // 参考：packages/core/src/types/interfaces/i-document-data.ts 第 109-115 行
    private static final char PARAGRAPH_END = '\r'; // \r 段落结束
    private static final char SECTION_BREAK = '\n'; // \n 分节符
    private static final char TABLE_START = '\u001A'; // \x1A 表格开始
    private static final char TABLE_ROW_START = '\u001B'; // \x1B 表格行开始
    private static final char TABLE_CELL_START = '\u001C'; // \x1C 表格单元格开始
    private static final char TABLE_CELL_END = '\u001D'; // \x1D 表格单元格结束
    private static final char TABLE_ROW_END = '\u001E'; // \x1E 表格行结束 (修复：从 \u000E 改为 \u001E)
    private static final char TABLE_END = '\u001F'; // \x1F 表格结束 (修复：从 \u000F 改为 \u001F)

    /**
     * 将docx文档转换为Univer IDocumentData格式
     *
     * @param inputStream docx文件输入流
     * @return IDocumentData对象
     * @throws IOException 文件读取异常
     */
    public static IDocumentData convert(InputStream inputStream) throws IOException {
        return convert(inputStream, null);
    }

    /**
     * 将docx文档转换为Univer IDocumentData格式
     *
     * @param inputStream docx文件输入流
     * @param documentId 文档ID，如果为null则自动生成
     * @return IDocumentData对象
     * @throws IOException 文件读取异常
     */
    public static IDocumentData convert(InputStream inputStream, String documentId)
            throws IOException {
        try (XWPFDocument document = new XWPFDocument(inputStream)) {
            IDocumentData documentData = new IDocumentData();

            documentData.setId(documentId != null ? documentId : UUID.randomUUID().toString());
            documentData.setRev(1);
            documentData.setLocale("zhCN"); // 默认语言
            documentData.setTitle(document.getProperties().getCoreProperties().getTitle());
            documentData.setSettings(new HashMap<>());
            documentData.setDrawings(new HashMap<>());
            documentData.setDrawingsOrder(new ArrayList<>());
            documentData.setResources(createDefaultResources());
            documentData.setTableSource(new HashMap<>());

            IDocumentData.DocumentBody body = convertBody(document);
            documentData.setBody(body);

            IDocumentData.DocumentStyle documentStyle = convertDocumentStyle(document);
            documentData.setDocumentStyle(documentStyle);

            // 转换页眉页脚
            Map<String, IDocumentData.HeaderData> headers = convertHeaders(document);
            documentData.setHeaders(headers);

            Map<String, IDocumentData.FooterData> footers = convertFooters(document);
            documentData.setFooters(footers);

            // 转换列表定义
            Map<String, IDocumentData.ListDefinition> lists = convertLists(document);
            documentData.setLists(lists);

            return documentData;
        }
    }

    /**
     * 转换文档主体内容
     *
     * <p>关键流程： 1. 首先构建 dataStream、paragraphs、tables 2. 然后调用 convertSectionBreaks 添加分节符到 dataStream
     * 3. 最后设置完整的 body 数据
     */
    private static IDocumentData.DocumentBody convertBody(XWPFDocument document) {
        IDocumentData.DocumentBody body = new IDocumentData.DocumentBody();

        StringBuilder dataStream = new StringBuilder();
        List<IDocumentData.TextRun> textRuns = new ArrayList<>();
        List<IDocumentData.Paragraph> paragraphs = new ArrayList<>();
        List<IDocumentData.Table> tables = new ArrayList<>();

        int currentIndex = 0;

        // 遍历文档中的所有元素（段落和表格）
        for (IBodyElement element : document.getBodyElements()) {
            if (element instanceof XWPFParagraph) {
                XWPFParagraph paragraph = (XWPFParagraph) element;
                currentIndex =
                        processParagraph(paragraph, dataStream, textRuns, paragraphs, currentIndex);
            } else if (element instanceof XWPFTable) {
                XWPFTable table = (XWPFTable) element;
                currentIndex =
                        processTable(table, dataStream, textRuns, paragraphs, tables, currentIndex);
            }
        }

        // 修复：先不添加 \n，让 convertSectionBreaks 处理
        // 转换分节符（会在 dataStream 末尾添加 \n）
        List<IDocumentData.SectionBreak> sectionBreaks = convertSectionBreaks(document, dataStream);

        body.setDataStream(dataStream.toString());
        body.setTextRuns(textRuns.isEmpty() ? Collections.emptyList() : textRuns);
        body.setParagraphs(paragraphs.isEmpty() ? Collections.emptyList() : paragraphs);
        body.setTables(tables.isEmpty() ? Collections.emptyList() : tables);
        body.setSectionBreaks(sectionBreaks);
        body.setCustomBlocks(Collections.emptyList());
        body.setCustomRanges(Collections.emptyList());
        body.setCustomDecorations(Collections.emptyList());

        log.info(
                "成功转换docx文档，段落数: {}, 分节符数: {}, 文本长度: {}",
                paragraphs.size(),
                sectionBreaks.size(),
                dataStream.length());

        return body;
    }

    /**
     * 处理段落
     *
     * <p>关键设计：para.startIndex 必须指向 dataStream 中 PARAGRAPH_END (\r) 的位置 这样 Univer 才能正确识别段落边界
     *
     * <p>修复：处理 run text 中的软换行(\n)，将其转换为正式段落 Word 中 Shift+Enter 创建的软换行（\n）需要转换为段落（\r）
     */
    private static int processParagraph(
            XWPFParagraph paragraph,
            StringBuilder dataStream,
            List<IDocumentData.TextRun> textRuns,
            List<IDocumentData.Paragraph> paragraphs,
            int currentIndex) {
        // 第一步：收集所有 run 的文本，并识别软换行
        List<String> lineTexts = new ArrayList<>();
        StringBuilder currentLine = new StringBuilder();

        List<XWPFRun> runs = paragraph.getRuns();
        for (XWPFRun run : runs) {
            String text = run.text();
            if (text == null || text.isEmpty()) {
                continue;
            }

            // 处理 run 中的换行符（软换行：\n）
            // split("\n", -1) 保留末尾的空字符串，确保正确处理换行符
            String[] lines = text.split("\n", -1);

            for (int i = 0; i < lines.length; i++) {
                if (i > 0) {
                    // 遇到换行符，保存当前行
                    lineTexts.add(currentLine.toString());
                    currentLine = new StringBuilder();
                }
                currentLine.append(lines[i]);
            }
        }

        // 添加最后一行
        if (currentLine.length() > 0 || !lineTexts.isEmpty()) {
            lineTexts.add(currentLine.toString());
        }

        // 如果没有行（空段落），创建一个空行
        if (lineTexts.isEmpty()) {
            lineTexts.add("");
        }

        // 第二步：为每一行创建段落和文本样式信息
        for (int lineIdx = 0; lineIdx < lineTexts.size(); lineIdx++) {
            String lineText = lineTexts.get(lineIdx);

            // 第三步：处理行内的文本
            if (!lineText.isEmpty()) {
                int startIndex = currentIndex;
                dataStream.append(lineText);
                currentIndex += lineText.length();
                int endIndex = currentIndex;

                // 创建文本样式运行
                IDocumentData.TextRun textRun = new IDocumentData.TextRun();
                textRun.setSt(startIndex);
                textRun.setEd(endIndex);

                // 转换文本样式（使用第一个 run 的样式作为整行的样式）
                IDocumentData.TextStyle textStyle = null;
                if (!runs.isEmpty()) {
                    textStyle = convertTextStyle(runs.get(0));
                } else {
                    textStyle = new IDocumentData.TextStyle();
                }
                textRun.setTs(textStyle);

                textRuns.add(textRun);
            }

            // 第四步：添加段落结束符 \r
            int paragraphEndIndex = currentIndex;
            dataStream.append(PARAGRAPH_END);
            currentIndex++;

            // 第五步：创建段落信息
            IDocumentData.Paragraph para = new IDocumentData.Paragraph();
            para.setStartIndex(paragraphEndIndex);

            // 转换段落样式（所有行使用原始段落的样式）
            IDocumentData.ParagraphStyle paragraphStyle = convertParagraphStyle(paragraph);
            if (paragraphStyle != null) {
                para.setParagraphStyle(paragraphStyle);
            }

            // 检查是否为列表项（仅在第一行应用）
            if (lineIdx == 0) {
                IDocumentData.Bullet bullet = checkListBullet(paragraph);
                if (bullet != null) {
                    para.setBullet(bullet);
                }
            }

            paragraphs.add(para);
        }

        return currentIndex;
    }

    /**
     * 处理表格
     *
     * <p>支持的表格属性： - 表格列：tableColumns (列宽) - 表格行：trHeight, cantSplit, isFirstRow, repeatHeaderRow -
     * 单元格：margin, rowSpan, columnSpan, backgroundColor, borders
     *
     * <p>注意：使用 Univer 标准的表格特殊字符 TABLE_ROW_END = \x1E (表格行结束) TABLE_END = \x1F (表格结束)
     */
    private static int processTable(
            XWPFTable table,
            StringBuilder dataStream,
            List<IDocumentData.TextRun> textRuns,
            List<IDocumentData.Paragraph> paragraphs,
            List<IDocumentData.Table> tables,
            int currentIndex) {
        int tableStartIndex = currentIndex;

        // 表格开始标记
        dataStream.append(TABLE_START);
        currentIndex++;

        List<IDocumentData.TableRow> tableRows = new ArrayList<>();
        List<IDocumentData.TableColumn> tableColumns = new ArrayList<>();

        // 先处理表格列信息
        int columnCount =
                table.getRows().isEmpty() ? 0 : table.getRows().get(0).getTableCells().size();
        for (int colIdx = 0; colIdx < columnCount; colIdx++) {
            IDocumentData.TableColumn column = new IDocumentData.TableColumn();
            // 列宽设置为默认值，可从第一行第一个单元格的宽度推导
            if (!table.getRows().isEmpty()
                    && colIdx < table.getRows().get(0).getTableCells().size()) {
                XWPFTableCell firstCell = table.getRows().get(0).getTableCells().get(colIdx);
                double width = firstCell.getWidth();
                IDocumentData.WidthInTableSize size = new IDocumentData.WidthInTableSize();
                size.setType(0); // UNSPECIFIED
                IDocumentData.NumberUnit numberUnit = new IDocumentData.NumberUnit();
                numberUnit.setV(width);
                numberUnit.setU(0); // POINT
                size.setWidth(numberUnit);
                column.setSize(size);
            }
            tableColumns.add(column);
        }

        // 遍历表格行
        for (int rowIdx = 0; rowIdx < table.getRows().size(); rowIdx++) {
            XWPFTableRow row = table.getRows().get(rowIdx);

            // 行开始标记
            dataStream.append(TABLE_ROW_START);
            currentIndex++;

            List<IDocumentData.TableCell> tableCells = new ArrayList<>();

            // 遍历单元格
            for (XWPFTableCell cell : row.getTableCells()) {
                // 单元格开始标记
                dataStream.append(TABLE_CELL_START);
                currentIndex++;

                int cellStartIndex = currentIndex;

                // 处理单元格中的段落
                for (XWPFParagraph cellPara : cell.getParagraphs()) {
                    currentIndex =
                            processParagraph(
                                    cellPara, dataStream, textRuns, paragraphs, currentIndex);
                }

                int cellEndIndex = currentIndex;

                // 单元格结束标记
                dataStream.append(TABLE_CELL_END);
                currentIndex++;

                // 创建单元格信息
                IDocumentData.TableCell tableCell = new IDocumentData.TableCell();
                tableCell.setStartIndex(cellStartIndex);
                tableCell.setEndIndex(cellEndIndex);

                // 设置单元格属性
                CTTcPr tcPr = cell.getCTTc().getTcPr();
                if (tcPr != null) {
                    // 单元格宽度
                    if (tcPr.getTcW() != null) {
                        IDocumentData.WidthInTableSize size = new IDocumentData.WidthInTableSize();
                        size.setType(1); // SPECIFIED
                        IDocumentData.NumberUnit numberUnit = new IDocumentData.NumberUnit();
                        Object widthVal = tcPr.getTcW().getW();
                        if (widthVal != null) {
                            Double width = toDouble(widthVal);
                            if (width != null) {
                                numberUnit.setV(width / 20.0); // 转换为磅
                            }
                        }
                        size.setWidth(numberUnit);
                        tableCell.setSize(size);
                    }

                    // 行合并
                    if (tcPr.getVMerge() != null) {
                        // 简化处理：检查是否是合并的起始行
                    }

                    // 列合并
                    if (tcPr.getGridSpan() != null) {
                        Object gridSpanVal = tcPr.getGridSpan().getVal();
                        if (gridSpanVal != null) {
                            Double gridSpan = toDouble(gridSpanVal);
                            if (gridSpan != null && gridSpan > 1) {
                                tableCell.setColumnSpan(gridSpan.intValue());
                            }
                        }
                    }

                    // 单元格背景色
                    if (tcPr.getShd() != null) {
                        String bgColor = normalizeColor(tcPr.getShd().getFill());
                        if (bgColor != null) {
                            IDocumentData.ColorStyle bgColorStyle = new IDocumentData.ColorStyle();
                            bgColorStyle.setRgb(bgColor);
                            bgColorStyle.setTh(0);
                            tableCell.setBackgroundColor(bgColorStyle);
                        }
                    }

                    // 单元格边框
                    CTTcBorders borders = tcPr.getTcBorders();
                    if (borders != null) {
                        // 上边框
                        if (borders.getTop() != null) {
                            IDocumentData.TableCellBorder topBorder =
                                    convertTableCellBorder(borders.getTop());
                            if (topBorder != null) {
                                tableCell.setBorderTop(topBorder);
                            }
                        }
                        // 下边框
                        if (borders.getBottom() != null) {
                            IDocumentData.TableCellBorder bottomBorder =
                                    convertTableCellBorder(borders.getBottom());
                            if (bottomBorder != null) {
                                tableCell.setBorderBottom(bottomBorder);
                            }
                        }
                        // 左边框
                        if (borders.getLeft() != null) {
                            IDocumentData.TableCellBorder leftBorder =
                                    convertTableCellBorder(borders.getLeft());
                            if (leftBorder != null) {
                                tableCell.setBorderLeft(leftBorder);
                            }
                        }
                        // 右边框
                        if (borders.getRight() != null) {
                            IDocumentData.TableCellBorder rightBorder =
                                    convertTableCellBorder(borders.getRight());
                            if (rightBorder != null) {
                                tableCell.setBorderRight(rightBorder);
                            }
                        }
                    }

                    // 单元格边距
                    CTTcMar tcMar = tcPr.getTcMar();
                    if (tcMar != null) {
                        IDocumentData.TableCellMargin margin = new IDocumentData.TableCellMargin();
                        if (tcMar.getTop() != null) {
                            IDocumentData.NumberUnit topMargin = new IDocumentData.NumberUnit();
                            topMargin.setV(twipsToPixels(tcMar.getTop().getW()));
                            margin.setTop(topMargin);
                        }
                        if (tcMar.getBottom() != null) {
                            IDocumentData.NumberUnit bottomMargin = new IDocumentData.NumberUnit();
                            bottomMargin.setV(twipsToPixels(tcMar.getBottom().getW()));
                            margin.setBottom(bottomMargin);
                        }
                        if (tcMar.getLeft() != null) {
                            IDocumentData.NumberUnit leftMargin = new IDocumentData.NumberUnit();
                            leftMargin.setV(twipsToPixels(tcMar.getLeft().getW()));
                            margin.setStart(leftMargin);
                        }
                        if (tcMar.getRight() != null) {
                            IDocumentData.NumberUnit rightMargin = new IDocumentData.NumberUnit();
                            rightMargin.setV(twipsToPixels(tcMar.getRight().getW()));
                            margin.setEnd(rightMargin);
                        }
                        tableCell.setMargin(margin);
                    }

                    // 单元格垂直对齐
                    if (tcPr.getVAlign() != null) {
                        STVerticalJc.Enum vAlign = tcPr.getVAlign().getVal();
                        if (vAlign != null) {
                            // 0=TOP, 1=CENTER, 2=BOTTOM
                            tableCell.setVAlign(vAlign.intValue());
                        }
                    }
                }

                tableCells.add(tableCell);
            }

            // 行结束标记
            dataStream.append(TABLE_ROW_END);
            currentIndex++;

            IDocumentData.TableRow tableRow = new IDocumentData.TableRow();
            tableRow.setTableCells(tableCells);

            // 设置行属性
            CTTrPr trPr = row.getCtRow().getTrPr();
            if (trPr != null) {
                // 是否为首行（表头行）
                if (rowIdx == 0) {
                    tableRow.setIsFirstRow(1);
                }
            } else if (rowIdx == 0) {
                tableRow.setIsFirstRow(1);
            }

            tableRows.add(tableRow);
        }

        // 表格结束标记
        dataStream.append(TABLE_END);
        currentIndex++;

        int tableEndIndex = currentIndex;

        // 创建表格信息
        IDocumentData.Table tableData = new IDocumentData.Table();
        tableData.setStartIndex(tableStartIndex);
        tableData.setEndIndex(tableEndIndex);
        tableData.setTableRows(tableRows);
        tableData.setTableColumns(tableColumns);

        tables.add(tableData);

        return currentIndex;
    }

    /** 转换表格单元格边框 */
    private static IDocumentData.TableCellBorder convertTableCellBorder(CTBorder border) {
        if (border == null) {
            return null;
        }

        IDocumentData.TableCellBorder cellBorder = new IDocumentData.TableCellBorder();

        // 边框颜色
        String borderColor = normalizeColor(border.getColor());
        if (borderColor != null) {
            IDocumentData.ColorStyle color = new IDocumentData.ColorStyle();
            color.setRgb(borderColor);
            color.setTh(0);
            cellBorder.setColor(color);
        }

        // 边框宽度
        BigInteger sz = border.getSz();
        if (sz != null) {
            IDocumentData.NumberUnit width = new IDocumentData.NumberUnit();
            // 边框宽度单位为 1/8 磅
            width.setV(sz.doubleValue() / 8.0);
            cellBorder.setWidth(width);
        }

        // 边框线型
        Object styleEnum = border.getVal();
        if (styleEnum != null) {
            cellBorder.setDashStyle(convertBorderStyle(styleEnum));
        }

        return cellBorder;
    }

    /** 转换边框线型 */
    private static int convertBorderStyle(Object borderVal) {
        if (borderVal == null) {
            return 0; // SOLID
        }
        String val = borderVal.toString().toUpperCase();
        if (val.contains("DOTTED") || val.contains("DOT")) {
            return 1; // DOT
        } else if (val.contains("DASHED") || val.contains("DASH")) {
            return 2; // DASH
        }
        return 0; // SOLID
    }

    /**
     * 转换文本样式
     *
     * <p>支持的样式属性： - 字体：ff (fontFamily), fs (fontSize) - 文字效果：bl (bold), it (italic) - 文字装饰：ul
     * (underline), st (strikethrough) - 颜色：cl (foreground color), bg (background color) - 上下标：va
     * (vertical alignment / baseline offset)
     */
    private static IDocumentData.TextStyle convertTextStyle(XWPFRun run) {
        IDocumentData.TextStyle textStyle = new IDocumentData.TextStyle();

        // 字体名称
        String fontFamily = run.getFontFamily();
        if (fontFamily != null && !fontFamily.isEmpty()) {
            textStyle.setFf(fontFamily);
        }

        // 字体大小 - 从半磅转换为磅
        int fontSize = run.getFontSize();
        if (fontSize > 0) {
            textStyle.setFs(fontSize / 2.0);
        }

        // 粗体
        if (run.isBold()) {
            textStyle.setBl(1);
        }

        // 斜体
        if (run.isItalic()) {
            textStyle.setIt(1);
        }

        // 文字颜色
        String color = run.getColor();
        if (color != null && !color.isEmpty() && !color.equals("auto")) {
            IDocumentData.ColorStyle colorStyle = new IDocumentData.ColorStyle();
            if (color.startsWith("#")) {
                colorStyle.setRgb(color);
            } else {
                colorStyle.setRgb("#" + color);
            }
            colorStyle.setTh(0);
            textStyle.setCl(colorStyle);
        }

        // 获取运行属性以获取更多样式信息
        CTR ctr = run.getCTR();
        if (ctr != null && ctr.getRPr() != null) {
            CTRPr rPr = ctr.getRPr();

            // 下划线 - 修复：只有在实际有下划线时才设置
            if (rPr.sizeOfUArray() > 0) {
                CTUnderline underline = rPr.getUArray(0);
                Object ulVal = underline.getVal();
                String underlineValue = ulVal != null ? ulVal.toString() : null;

                // 只有当下划线值不是 "none" 时才添加下划线样式
                if (underlineValue != null && !underlineValue.equalsIgnoreCase("none")) {
                    IDocumentData.TextDecoration ul = new IDocumentData.TextDecoration();
                    ul.setS(1); // 显示下划线
                    ul.setT(0);
                    String underlineColor = normalizeColor(underline.getColor());
                    if (underlineColor != null) {
                        IDocumentData.ColorStyle ulColor = new IDocumentData.ColorStyle();
                        ulColor.setRgb(underlineColor);
                        ulColor.setTh(0);
                        ul.setC(ulColor);
                    }
                    textStyle.setUl(ul);
                }
            }

            // 删除线
            if (rPr.sizeOfStrikeArray() > 0) {
                CTOnOff strike = rPr.getStrikeArray(0);
                if (isOn(strike)) {
                    IDocumentData.TextDecoration st = new IDocumentData.TextDecoration();
                    st.setS(1);
                    st.setT(0);
                    textStyle.setSt(st);
                }
            }

            // 上下标
            if (rPr.sizeOfVertAlignArray() > 0) {
                CTVerticalAlignRun vertAlignRun = rPr.getVertAlignArray(0);
                STVerticalAlignRun.Enum vertAlign =
                        vertAlignRun != null ? vertAlignRun.getVal() : null;
                if (vertAlign != null) {
                    switch (vertAlign.intValue()) {
                        case STVerticalAlignRun.INT_SUPERSCRIPT:
                            textStyle.setVa(1); // 上标
                            break;
                        case STVerticalAlignRun.INT_SUBSCRIPT:
                            textStyle.setVa(2); // 下标
                            break;
                        default:
                            textStyle.setVa(0); // 正常
                            break;
                    }
                }
            }

            // 背景色 / 高亮色
            if (rPr.sizeOfShdArray() > 0) {
                CTShd shd = rPr.getShdArray(0);
                String fillColor = normalizeColor(shd != null ? shd.getFill() : null);
                if (fillColor != null) {
                    IDocumentData.ColorStyle bg = new IDocumentData.ColorStyle();
                    bg.setRgb(fillColor);
                    bg.setTh(0);
                    textStyle.setBg(bg);
                }
            }
        }

        return textStyle;
    }

    /**
     * 转换段落样式
     *
     * <p>支持的段落属性： - 对齐方式：horizontalAlign (left/center/right/justified) - 间距：lineSpacing,
     * spaceAbove, spaceBelow - 缩进：indentStart, indentEnd, indentFirstLine, hanging - 制表位：tabStops -
     * 分页控制：keepLines, keepNext, widowControl - 网格对齐：snapToGrid
     */
    private static IDocumentData.ParagraphStyle convertParagraphStyle(XWPFParagraph paragraph) {
        IDocumentData.ParagraphStyle paragraphStyle = new IDocumentData.ParagraphStyle();

        // 水平对齐方式
        if (paragraph.getAlignment() != null) {
            Integer horizontalAlign = convertAlignment(paragraph.getAlignment());
            if (horizontalAlign != null) {
                paragraphStyle.setHorizontalAlign(horizontalAlign);
            }
        }

        // 获取段落属性
        CTP ctp = paragraph.getCTP();
        if (ctp != null && ctp.getPPr() != null) {
            CTPPr pPr = ctp.getPPr();

            // 行间距
            if (pPr.getSpacing() != null) {
                CTSpacing spacing = pPr.getSpacing();

                // 行间距值
                Double lineValue = toDouble(spacing.getLine());
                if (lineValue != null) {
                    // 行间距以240为单位，240 = 单倍行距
                    double lineSpacing = lineValue / 240.0;
                    paragraphStyle.setLineSpacing(lineSpacing);
                }

                // 行间距规则
                if (spacing.getLineRule() != null) {
                    // 0=auto, 1=exact, 2=atLeast
                    paragraphStyle.setSpacingRule(spacing.getLineRule().intValue());
                }

                // 段前间距
                if (spacing.getBefore() != null) {
                    IDocumentData.MarginData spaceAbove = new IDocumentData.MarginData();
                    spaceAbove.setV(twipsToPixels(spacing.getBefore()));
                    paragraphStyle.setSpaceAbove(spaceAbove);
                }

                // 段后间距
                if (spacing.getAfter() != null) {
                    IDocumentData.MarginData spaceBelow = new IDocumentData.MarginData();
                    spaceBelow.setV(twipsToPixels(spacing.getAfter()));
                    paragraphStyle.setSpaceBelow(spaceBelow);
                }
            }

            // 缩进设置
            if (pPr.getInd() != null) {
                CTInd ind = pPr.getInd();

                // 左缩进
                if (ind.getLeft() != null) {
                    IDocumentData.MarginData indentStart = new IDocumentData.MarginData();
                    indentStart.setV(twipsToPixels(ind.getLeft()));
                    paragraphStyle.setIndentStart(indentStart);
                }

                // 右缩进
                if (ind.getRight() != null) {
                    IDocumentData.MarginData indentEnd = new IDocumentData.MarginData();
                    indentEnd.setV(twipsToPixels(ind.getRight()));
                    paragraphStyle.setIndentEnd(indentEnd);
                }

                // 首行缩进
                if (ind.getFirstLine() != null) {
                    IDocumentData.MarginData indentFirstLine = new IDocumentData.MarginData();
                    indentFirstLine.setV(twipsToPixels(ind.getFirstLine()));
                    paragraphStyle.setIndentFirstLine(indentFirstLine);
                }

                // 悬挂缩进
                if (ind.getHanging() != null) {
                    IDocumentData.MarginData hanging = new IDocumentData.MarginData();
                    hanging.setV(twipsToPixels(ind.getHanging()));
                    paragraphStyle.setHanging(hanging);
                }
            }

            // 制表位
            if (pPr.getTabs() != null && pPr.getTabs().getTabList() != null) {
                List<IDocumentData.TabStop> tabStops = new ArrayList<>();
                for (CTTabStop tab : pPr.getTabs().getTabList()) {
                    IDocumentData.TabStop tabStop = new IDocumentData.TabStop();
                    tabStop.setOffset(twipsToPixels(tab.getPos()));
                    tabStop.setAlignment(tab.getVal() != null ? tab.getVal().intValue() : 0);
                    tabStops.add(tabStop);
                }
                if (!tabStops.isEmpty()) {
                    paragraphStyle.setTabStops(tabStops);
                }
            }

            // 是否遵循文档网格
            if (pPr.getSnapToGrid() != null) {
                paragraphStyle.setSnapToGrid(onOffToInt(pPr.getSnapToGrid()));
            }

            // 孤行控制
            if (pPr.getWidowControl() != null) {
                paragraphStyle.setWidowControl(onOffToInt(pPr.getWidowControl()));
            }
        }

        return paragraphStyle;
    }

    /** 转换对齐方式 */
    private static Integer convertAlignment(
            org.apache.poi.xwpf.usermodel.ParagraphAlignment alignment) {
        switch (alignment) {
            case LEFT:
            case START:
                return 0; // LEFT
            case CENTER:
                return 1; // CENTER
            case RIGHT:
            case END:
                return 2; // RIGHT
            case BOTH:
                return 3; // JUSTIFIED
            default:
                return null;
        }
    }

    /** 转换文档样式 */
    private static IDocumentData.DocumentStyle convertDocumentStyle(XWPFDocument document) {
        IDocumentData.DocumentStyle documentStyle = new IDocumentData.DocumentStyle();

        // 设置默认页面大小（A4）
        IDocumentData.PageSize pageSize = new IDocumentData.PageSize();
        pageSize.setWidth(595.0); // A4宽度（像素）
        pageSize.setHeight(842.0); // A4高度（像素）
        documentStyle.setPageSize(pageSize);

        // 设置默认边距
        documentStyle.setMarginTop(72.0); // 1英寸
        documentStyle.setMarginBottom(72.0);
        documentStyle.setMarginLeft(72.0);
        documentStyle.setMarginRight(72.0);
        documentStyle.setMarginHeader(36.0);
        documentStyle.setMarginFooter(36.0);

        documentStyle.setDefaultTabStop(28.0);
        documentStyle.setDocumentFlavor(1);
        documentStyle.setTextStyle(new IDocumentData.TextStyle());
        documentStyle.setRenderConfig(new HashMap<>());

        return documentStyle;
    }

    /** 缇转换为像素（支持多种数值类型） */
    private static double twipsToPixels(Object twips) {
        Double value = toDouble(twips);
        if (value == null) {
            return 0.0;
        }
        return value * TWIPS_TO_PIXEL;
    }

    /** 缇转换为像素 */
    private static double twipsToPixels(BigInteger twips) {
        return twipsToPixels((Object) twips);
    }

    /** 缇转换为像素（重载方法，接受int参数） */
    private static double twipsToPixels(int twips) {
        return twips * TWIPS_TO_PIXEL;
    }

    /** 将多种对象类型转换为Double */
    private static Double toDouble(Object value) {
        if (value == null) {
            return null;
        }
        if (value instanceof Double) {
            return (Double) value;
        }
        if (value instanceof Float) {
            return ((Float) value).doubleValue();
        }
        if (value instanceof BigDecimal) {
            return ((BigDecimal) value).doubleValue();
        }
        if (value instanceof BigInteger) {
            return ((BigInteger) value).doubleValue();
        }
        if (value instanceof Number) {
            return ((Number) value).doubleValue();
        }
        if (value instanceof byte[]) {
            return new BigInteger(1, (byte[]) value).doubleValue();
        }
        if (value instanceof SimpleValue) {
            SimpleValue simpleValue = (SimpleValue) value;
            if (simpleValue.isNil()) {
                return null;
            }
            try {
                return simpleValue.getDoubleValue();
            } catch (NumberFormatException e) {
                String str = simpleValue.getStringValue();
                return parseDoubleSafely(str);
            }
        }
        if (value instanceof String) {
            return parseDoubleSafely((String) value);
        }
        return parseDoubleSafely(value.toString());
    }

    private static Double parseDoubleSafely(String value) {
        if (value == null) {
            return null;
        }
        String trimmed = value.trim();
        if (trimmed.isEmpty()) {
            return null;
        }
        try {
            return Double.parseDouble(trimmed);
        } catch (NumberFormatException e) {
            return null;
        }
    }

    /** 将CTOnOff转换为整数标记（0或1） */
    private static int onOffToInt(CTOnOff onOff) {
        return isOn(onOff) ? 1 : 0;
    }

    /** 判断CTOnOff是否开启 */
    private static boolean isOn(CTOnOff onOff) {
        if (onOff == null) {
            return false;
        }
        Object val = onOff.getVal();
        if (val == null) {
            return true;
        }
        if (val instanceof Boolean) {
            return (Boolean) val;
        }
        if (val instanceof Number) {
            return ((Number) val).intValue() != 0;
        }
        if (val instanceof SimpleValue) {
            SimpleValue simpleValue = (SimpleValue) val;
            if (simpleValue.isNil()) {
                return false;
            }
            try {
                return simpleValue.getBooleanValue();
            } catch (NumberFormatException e) {
                String str = simpleValue.getStringValue();
                return isTruthyString(str);
            }
        }
        return isTruthyString(val.toString());
    }

    private static boolean isTruthyString(String value) {
        if (value == null) {
            return false;
        }
        String trimmed = value.trim();
        if (trimmed.isEmpty()) {
            return false;
        }
        return !("0".equals(trimmed)
                || "false".equalsIgnoreCase(trimmed)
                || "off".equalsIgnoreCase(trimmed)
                || "no".equalsIgnoreCase(trimmed));
    }

    /** 规范化十六进制颜色值，带上#前缀并过滤auto */
    private static String normalizeColor(Object colorObj) {
        if (colorObj == null) {
            return null;
        }
        if (colorObj instanceof SimpleValue) {
            SimpleValue simpleValue = (SimpleValue) colorObj;
            if (simpleValue.isNil()) {
                return null;
            }
            return normalizeColor(simpleValue.getStringValue());
        }
        if (colorObj instanceof byte[]) {
            String hex = bytesToHex((byte[]) colorObj);
            return hex == null ? null : ensureHexPrefix(hex);
        }
        return ensureHexPrefix(colorObj.toString());
    }

    private static String ensureHexPrefix(String color) {
        if (color == null) {
            return null;
        }
        String trimmed = color.trim();
        if (trimmed.isEmpty() || "auto".equalsIgnoreCase(trimmed)) {
            return null;
        }
        return trimmed.startsWith("#") ? trimmed : "#" + trimmed;
    }

    private static String bytesToHex(byte[] data) {
        if (data == null || data.length == 0) {
            return null;
        }
        char[] hexChars = new char[data.length * 2];
        final char[] hexArray = "0123456789ABCDEF".toCharArray();
        for (int i = 0; i < data.length; i++) {
            int v = data[i] & 0xFF;
            hexChars[i * 2] = hexArray[v >>> 4];
            hexChars[i * 2 + 1] = hexArray[v & 0x0F];
        }
        return new String(hexChars);
    }

    /** 转换列表定义 */
    private static Map<String, IDocumentData.ListDefinition> convertLists(XWPFDocument document) {
        Map<String, IDocumentData.ListDefinition> lists = new HashMap<>();

        // 从文档中提取列表定义
        // 这里需要访问文档的 numbering.xml 部分
        // 由于 POI 的限制，我们创建一些默认的列表定义

        // 创建默认的有序列表定义
        IDocumentData.ListDefinition orderedList = new IDocumentData.ListDefinition();
        orderedList.setListType("1");
        List<IDocumentData.ListLevel> orderedLevels = new ArrayList<>();

        // 创建多级有序列表
        for (int i = 0; i < 9; i++) {
            IDocumentData.ListLevel level = new IDocumentData.ListLevel();
            level.setStartNumber(0);
            level.setGlyphType(2); // 数字
            level.setBulletAlignment(1);
            level.setGlyphFormat("%" + (i + 1) + ".");
            level.setGlyphSymbol(null);

            // 设置段落属性
            IDocumentData.ListParagraphProperties paragraphProps =
                    new IDocumentData.ListParagraphProperties();
            IDocumentData.MarginData indentStart = new IDocumentData.MarginData();
            indentStart.setV(24.0 + i * 56.0); // 递增缩进
            paragraphProps.setIndentStart(indentStart);

            IDocumentData.MarginData hanging = new IDocumentData.MarginData();
            hanging.setV(24.0);
            paragraphProps.setHanging(hanging);

            level.setParagraphProperties(paragraphProps);
            orderedLevels.add(level);
        }
        orderedList.setNestingLevel(orderedLevels);
        lists.put("1", orderedList);

        // 创建默认的无序列表定义
        IDocumentData.ListDefinition unorderedList = new IDocumentData.ListDefinition();
        unorderedList.setListType("2");
        List<IDocumentData.ListLevel> unorderedLevels = new ArrayList<>();

        IDocumentData.ListLevel bulletLevel = new IDocumentData.ListLevel();
        bulletLevel.setStartNumber(0);
        bulletLevel.setGlyphType(2);
        bulletLevel.setBulletAlignment(1);
        bulletLevel.setGlyphFormat("•");
        bulletLevel.setGlyphSymbol("•");

        IDocumentData.ListParagraphProperties bulletProps =
                new IDocumentData.ListParagraphProperties();
        IDocumentData.MarginData bulletIndent = new IDocumentData.MarginData();
        bulletIndent.setV(24.0);
        bulletProps.setIndentStart(bulletIndent);
        bulletLevel.setParagraphProperties(bulletProps);

        unorderedLevels.add(bulletLevel);
        unorderedList.setNestingLevel(unorderedLevels);
        lists.put("2", unorderedList);

        return lists;
    }

    /** 检查段落是否为列表项 */
    private static IDocumentData.Bullet checkListBullet(XWPFParagraph paragraph) {
        CTP ctp = paragraph.getCTP();
        if (ctp != null && ctp.getPPr() != null) {
            CTPPr pPr = ctp.getPPr();
            if (pPr.getNumPr() != null) {
                CTNumPr numPr = pPr.getNumPr();

                IDocumentData.Bullet bullet = new IDocumentData.Bullet();

                // 获取列表ID
                if (numPr.getNumId() != null && numPr.getNumId().getVal() != null) {
                    bullet.setListId(numPr.getNumId().getVal().toString());
                }

                // 获取嵌套层级
                if (numPr.getIlvl() != null && numPr.getIlvl().getVal() != null) {
                    bullet.setNestingLevel(numPr.getIlvl().getVal().intValue());
                }

                // 设置列表类型（简化处理）
                bullet.setListType("1"); // 默认为有序列表

                return bullet;
            }
        }
        return null;
    }

    /**
     * 转换分节符
     *
     * <p>修复：接收 StringBuilder 而不是已经构建的 body，这样可以正确添加 \n 并计算其位置 关键：sectionBreak.startIndex 必须指向
     * dataStream 中 SECTION_BREAK (\n) 的位置
     */
    private static List<IDocumentData.SectionBreak> convertSectionBreaks(
            XWPFDocument document, StringBuilder dataStream) {
        List<IDocumentData.SectionBreak> sectionBreaks = new ArrayList<>();

        // 获取文档的所有节
        List<XWPFHeader> headers = document.getHeaderList();
        List<XWPFFooter> footers = document.getFooterList();

        // 创建默认的分节符（基于文档样式）
        IDocumentData.SectionBreak sectionBreak = new IDocumentData.SectionBreak();

        // 设置页面大小（从文档样式获取）
        IDocumentData.PageSize pageSize = new IDocumentData.PageSize();
        pageSize.setWidth(595.0); // A4宽度
        pageSize.setHeight(842.0); // A4高度
        sectionBreak.setPageSize(pageSize);

        // 设置边距
        sectionBreak.setMarginTop(75.6);
        sectionBreak.setMarginBottom(75.6);
        sectionBreak.setMarginLeft(94.53);
        sectionBreak.setMarginRight(75.6);
        sectionBreak.setMarginHeader(56.73);
        sectionBreak.setMarginFooter(66.13);

        // 设置其他属性
        sectionBreak.setLinePitch(20.8);
        sectionBreak.setGridType(1);
        sectionBreak.setDocumentFlavor(0);
        sectionBreak.setRenderConfig(new HashMap<>());
        sectionBreak.setUseFirstPageHeaderFooter(1);
        sectionBreak.setUseEvenPageHeaderFooter(1);

        // 设置页眉页脚引用ID（如果有的话）
        if (!headers.isEmpty()) {
            sectionBreak.setFirstPageHeaderId("rId4");
            sectionBreak.setEvenPageHeaderId("rId3");
        }
        if (!footers.isEmpty()) {
            sectionBreak.setDefaultFooterId("rId5");
            sectionBreak.setEvenPageFooterId("rId6");
        }

        // 修复：先记录分节符的位置，再添加 \n
        int sectionBreakIndex = dataStream.length();
        dataStream.append(SECTION_BREAK); // 添加分节符到 dataStream

        // 设置起始位置（指向分节符的位置）
        sectionBreak.setStartIndex(sectionBreakIndex);

        sectionBreaks.add(sectionBreak);

        return sectionBreaks;
    }

    /** 转换页眉 */
    private static Map<String, IDocumentData.HeaderData> convertHeaders(XWPFDocument document) {
        Map<String, IDocumentData.HeaderData> headers = new HashMap<>();

        List<XWPFHeader> headerList = document.getHeaderList();
        int headerIndex = 0;

        for (XWPFHeader header : headerList) {
            IDocumentData.HeaderData headerData = new IDocumentData.HeaderData();
            String headerId = "rId" + (3 + headerIndex); // rId3, rId4, etc.
            headerData.setHeaderId(headerId);

            // 转换页眉内容体
            IDocumentData.DocumentBody headerBody = convertHeaderFooterBody(header.getParagraphs());
            headerData.setBody(headerBody);

            headers.put(headerId, headerData);
            headerIndex++;
        }

        return headers;
    }

    /** 转换页脚 */
    private static Map<String, IDocumentData.FooterData> convertFooters(XWPFDocument document) {
        Map<String, IDocumentData.FooterData> footers = new HashMap<>();

        List<XWPFFooter> footerList = document.getFooterList();
        int footerIndex = 0;

        for (XWPFFooter footer : footerList) {
            IDocumentData.FooterData footerData = new IDocumentData.FooterData();
            String footerId = "rId" + (5 + footerIndex); // rId5, rId6, etc.
            footerData.setFooterId(footerId);

            // 转换页脚内容体
            IDocumentData.DocumentBody footerBody = convertHeaderFooterBody(footer.getParagraphs());
            footerData.setBody(footerBody);

            footers.put(footerId, footerData);
            footerIndex++;
        }

        return footers;
    }

    /**
     * 转换页眉页脚内容体
     *
     * <p>关键：页眉页脚的 body 也需要包含 sectionBreak，startIndex 必须指向 \n 的位置
     */
    private static IDocumentData.DocumentBody convertHeaderFooterBody(
            List<XWPFParagraph> paragraphList) {
        IDocumentData.DocumentBody body = new IDocumentData.DocumentBody();

        StringBuilder dataStream = new StringBuilder();
        List<IDocumentData.TextRun> textRuns = new ArrayList<>();
        List<IDocumentData.Paragraph> paragraphs = new ArrayList<>();

        int currentIndex = 0;

        // 处理页眉页脚中的段落
        List<XWPFParagraph> safeParagraphs =
                paragraphList != null ? paragraphList : Collections.emptyList();
        for (XWPFParagraph paragraph : safeParagraphs) {
            currentIndex =
                    processParagraph(paragraph, dataStream, textRuns, paragraphs, currentIndex);
        }

        // 修复：先记录分节符的位置，再添加 \n
        int sectionBreakIndex = dataStream.length();
        dataStream.append(SECTION_BREAK);

        body.setDataStream(dataStream.toString());
        body.setTextRuns(textRuns.isEmpty() ? Collections.emptyList() : textRuns);
        body.setParagraphs(paragraphs.isEmpty() ? Collections.emptyList() : paragraphs);
        body.setTables(Collections.emptyList());

        IDocumentData.SectionBreak sectionBreak = new IDocumentData.SectionBreak();
        sectionBreak.setStartIndex(sectionBreakIndex); // 修复：指向 \n 的位置
        body.setSectionBreaks(Collections.singletonList(sectionBreak));

        body.setCustomBlocks(Collections.emptyList());
        body.setCustomRanges(Collections.emptyList());
        body.setCustomDecorations(Collections.emptyList());

        return body;
    }

    /** 创建默认资源 */
    private static List<IDocumentData.ResourceData> createDefaultResources() {
        List<IDocumentData.ResourceData> resources = new ArrayList<>();

        // 添加默认绘图插件资源
        IDocumentData.ResourceData docDrawingPlugin = new IDocumentData.ResourceData();
        docDrawingPlugin.setName("DOC_DRAWING_PLUGIN");
        docDrawingPlugin.setData("{\"data\":{},\"order\":[]}");
        resources.add(docDrawingPlugin);

        return resources;
    }
}
