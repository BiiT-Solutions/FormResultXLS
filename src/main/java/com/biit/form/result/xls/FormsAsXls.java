package com.biit.form.result.xls;

import com.biit.form.result.FormResult;
import com.biit.form.result.xls.exceptions.InvalidXlsElementException;
import com.biit.form.result.xls.logger.XlsExporterLog;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;

import java.io.ByteArrayOutputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

public class FormsAsXls {
    private List<FormResult> formResults;
    private List<String> formHeaders;

    public FormsAsXls(FormResult formResult, String formHeader) {
        this.formResults = new ArrayList<>();
        formResults.add(formResult);
        this.formHeaders = new ArrayList<>();
        formHeaders.add(formHeader);
    }

    public FormsAsXls(List<FormResult> formResults, List<String> formHeaders) {
        this.formResults = formResults;
        this.formHeaders = formHeaders;
    }

    public byte[] generate() throws InvalidXlsElementException {
        try {
            final HSSFWorkbook workbook = new HSSFWorkbook();

            new FormResultConversor().createXlsDocument(workbook, formResults, formHeaders);

            final ByteArrayOutputStream fileOut = new ByteArrayOutputStream();
            workbook.write(fileOut);
            workbook.close();

            try {
                return fileOut.toByteArray();
            } finally {
                fileOut.close();
            }
        } catch (Exception e) {
            XlsExporterLog.errorMessage(this.getClass().getName(), e);
            throw new InvalidXlsElementException(e);
        }
    }

    public void createFile(String path) throws IOException, InvalidXlsElementException {
        if (!path.endsWith(".xls")) {
            path += ".xls";
        }

        try (FileOutputStream fos = new FileOutputStream(path)) {
            fos.write(generate());
        }
    }

}
