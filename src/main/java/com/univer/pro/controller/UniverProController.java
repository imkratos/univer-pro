package com.univer.pro.controller;

import com.univer.pro.util.DocxToUniverConverter;
import com.univer.pro.util.IDocumentData;
import java.io.IOException;
import java.io.InputStream;
import lombok.extern.slf4j.Slf4j;
import org.springframework.http.HttpStatus;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

/** Univer 文档转换 REST API */
@Slf4j
@RestController
@RequestMapping("univer")
public class UniverProController {

    /**
     * 上传 Word 文档并导出为 Univer IDocumentData 格式
     *
     * @param file 上传的 Word 文档文件 (.docx)
     * @return IDocumentData JSON 格式的响应
     */
    @PostMapping("/import")
    public ResponseEntity<?> importToUniver(@RequestParam("file") MultipartFile file) {
        // 验证文件是否为空
        if (file.isEmpty()) {
            log.warn("上传的文件为空");
            return ResponseEntity.badRequest().body(new ErrorResponse("文件不能为空"));
        }

        // 验证文件类型
        String originalFilename = file.getOriginalFilename();
        if (originalFilename == null || !originalFilename.toLowerCase().endsWith(".docx")) {
            log.warn("不支持的文件类型: {}", originalFilename);
            return ResponseEntity.badRequest().body(new ErrorResponse("仅支持 .docx 格式的 Word 文档"));
        }

        try (InputStream inputStream = file.getInputStream()) {
            log.info("开始转换文档: {}, 大小: {} bytes", originalFilename, file.getSize());

            // 调用转换器
            IDocumentData documentData = DocxToUniverConverter.convert(inputStream);

            log.info("文档转换成功: {}", originalFilename);

            // 返回转换后的数据
            return ResponseEntity.ok(documentData);

        } catch (IOException e) {
            log.error("文件读取失败: {}", originalFilename, e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                    .body(new ErrorResponse("文件读取失败: " + e.getMessage()));
        } catch (Exception e) {
            log.error("文档转换失败: {}", originalFilename, e);
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                    .body(new ErrorResponse("文档转换失败: " + e.getMessage()));
        }
    }

    /** 错误响应类 */
    private static class ErrorResponse {
        private final String error;
        private final long timestamp;

        public ErrorResponse(String error) {
            this.error = error;
            this.timestamp = System.currentTimeMillis();
        }

        public String getError() {
            return error;
        }

        public long getTimestamp() {
            return timestamp;
        }
    }
}
