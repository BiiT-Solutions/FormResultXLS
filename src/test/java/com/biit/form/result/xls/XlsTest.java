package com.biit.form.result.xls;

import java.io.File;
import java.io.IOException;
import java.net.URISyntaxException;
import java.nio.file.Files;
import java.nio.file.Paths;

import org.dom4j.DocumentException;
import org.junit.Assert;
import org.testng.annotations.Test;

import com.biit.form.result.FormResult;
import com.biit.form.result.xls.exceptions.InvalidElementException;

@Test(groups = { "convertXls" })
public class XlsTest {
	private final static String FORM_AS_JSON = "Emin Formulario On-line.json";

	@Test
	public void createXlsFile() throws IOException, URISyntaxException, DocumentException, InvalidElementException {
		// Load form from json file in resources.
		String text = new String(Files.readAllBytes(Paths.get(getClass().getClassLoader().getResource(FORM_AS_JSON).toURI())));
		FormResult form = FormResult.fromJson(text);
		Assert.assertNotNull(form);

		// Convert to xls.
		FormAsXls xlsDocument = new FormAsXls(form);
		xlsDocument.createFile(System.getProperty("java.io.tmpdir") + File.separator + "XlsTest.xls");
	}
}
