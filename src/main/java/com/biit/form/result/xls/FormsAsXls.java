package com.biit.form.result.xls;

import java.io.ByteArrayOutputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;

import com.biit.form.result.FormResult;
import com.biit.form.result.xls.exceptions.InvalidXlsElementException;
import com.biit.form.result.xls.logger.XlsExporterLog;

public class FormsAsXls {
	private List<FormResult> formResults;

	public FormsAsXls(FormResult formResult) {
		this.formResults = new ArrayList<>();
		formResults.add(formResult);
	}

	public FormsAsXls(List<FormResult> formResults) {
		this.formResults = formResults;
	}

	public byte[] generate() throws InvalidXlsElementException {
		try {
			HSSFWorkbook workbook = new HSSFWorkbook();

			new FormResultConversor().createElementPdfStructure(workbook, formResults);

			ByteArrayOutputStream fileOut = new ByteArrayOutputStream();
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
