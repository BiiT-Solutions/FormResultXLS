package com.biit.form.result.xls;

import com.biit.form.result.FormResult;
import com.biit.form.result.xls.exceptions.InvalidXlsElementException;
import org.testng.Assert;
import org.testng.annotations.Test;

import java.io.File;
import java.io.IOException;
import java.net.URISyntaxException;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;

@Test(groups = {"convertXls"})
public class XlsTest {
    private final static String FORM_AS_JSON = "Ingram1.json";
    private final static String FORM_AS_JSON_2 = "Ingram2.json";
    private final static String FORM_AS_JSON_3 = "Ingram3.json";

    @Test
    public void columnNames() {
        Assert.assertEquals("A", FormResultConversor.getColumnName(0));
        Assert.assertEquals("B", FormResultConversor.getColumnName(1));
        Assert.assertEquals("AA", FormResultConversor.getColumnName(26));
        Assert.assertEquals("AB", FormResultConversor.getColumnName(27));
    }

    @Test
    public void createXlsFile() throws IOException, URISyntaxException, InvalidXlsElementException {
        // Load form from json file in resources.
        String text = new String(Files.readAllBytes(Paths.get(getClass().getClassLoader().getResource(FORM_AS_JSON).toURI())));
        FormResult form = FormResult.fromJson(text);
        Assert.assertNotNull(form);

        // Convert to xls.
        FormsAsXls xlsDocument = new FormsAsXls(form, FORM_AS_JSON);
        xlsDocument.createFile(System.getProperty("java.io.tmpdir") + File.separator + "xlsTest.xls");
    }

    @Test
    public void multipleXlsFile() throws IOException, URISyntaxException, InvalidXlsElementException {
        List<FormResult> formResults = new ArrayList<>();
        List<String> formHeaders = new ArrayList<>();
        // Load form from json file in resources.
        String text = new String(Files.readAllBytes(Paths.get(getClass().getClassLoader().getResource(FORM_AS_JSON).toURI())));
        FormResult form = FormResult.fromJson(text);
        Assert.assertNotNull(form);
        formResults.add(form);

        text = new String(Files.readAllBytes(Paths.get(getClass().getClassLoader().getResource(FORM_AS_JSON_2).toURI())));
        form = FormResult.fromJson(text);
        Assert.assertNotNull(form);
        formResults.add(form);

        text = new String(Files.readAllBytes(Paths.get(getClass().getClassLoader().getResource(FORM_AS_JSON_3).toURI())));
        form = FormResult.fromJson(text);
        Assert.assertNotNull(form);
        formResults.add(form);

        formHeaders.add(FORM_AS_JSON);
        formHeaders.add(FORM_AS_JSON_2);
        formHeaders.add(FORM_AS_JSON_3);

        // Convert to xls.
        FormsAsXls xlsDocument = new FormsAsXls(formResults, formHeaders);
        xlsDocument.createFile(System.getProperty("java.io.tmpdir") + File.separator + "multipleXlsTest.xls");
    }
}
