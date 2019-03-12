package com.biit.form.result.xls;

import java.io.ByteArrayOutputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;

import com.biit.form.result.FormResult;
import com.biit.form.result.xls.exceptions.InvalidElementException;
import com.biit.form.result.xls.logger.XlsExporterLog;

public class FormAsXls {
	private FormResult formResult;

	public FormAsXls(FormResult formResult) {
		super();
		this.formResult = formResult;
	}

	protected byte[] createPageXLS() throws InvalidElementException {
		try {
			HSSFWorkbook workbook = new HSSFWorkbook();
			HSSFSheet sheet = workbook.createSheet(formResult.getName());

			FormResultConversor.createElementPdfStructure(sheet, formResult, 0);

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
		}
		return null;
	}

	public void createFile(String path) throws IOException, InvalidElementException {
		if (!path.endsWith(".xls")) {
			path += ".xls";
		}

		try (FileOutputStream fos = new FileOutputStream(path)) {
			fos.write(createPageXLS());
		}
	}

}
