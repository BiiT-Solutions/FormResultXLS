package com.biit.form.result.xls;

import com.biit.form.result.FormResult;
import com.biit.form.result.xls.exceptions.InvalidXlsElementException;
import org.testng.Assert;
import org.testng.annotations.AfterClass;
import org.testng.annotations.BeforeClass;
import org.testng.annotations.Test;

import java.io.File;
import java.io.IOException;
import java.net.URISyntaxException;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;

@Test(groups = {"convertXls"})
public class FiveFrustrationsXlsTest {
    private static final String OUTPUT_FOLDER = System.getProperty("java.io.tmpdir") + File.separator + "XmlForms";
    private static final String FORM_AS_JSON = "The 5 Frustrations on Teamworking 1.json";
    private static final String FORM_AS_JSON_2 = "The 5 Frustrations on Teamworking 2.json";
    private static final String FORM_AS_JSON_3 = "The 5 Frustrations on Teamworking 3.json";

    @BeforeClass
    public void prepareFolder() throws IOException {
        Files.createDirectories(Paths.get(OUTPUT_FOLDER));
    }

    @Test
    public void columnNames() {
        Assert.assertEquals("A", FormResultConversorIngram.getColumnName(0));
        Assert.assertEquals("B", FormResultConversorIngram.getColumnName(1));
        Assert.assertEquals("AA", FormResultConversorIngram.getColumnName(26));
        Assert.assertEquals("AB", FormResultConversorIngram.getColumnName(27));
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

        formHeaders.add("Henri d’Aramitz");
        formHeaders.add("Athos d’Hauteville");
        formHeaders.add("Isaac de Portau");

        // Convert to xls.
        FormsAsXls xlsDocument = new FormsAsXls(formResults, formHeaders);
        xlsDocument.createFile(OUTPUT_FOLDER + File.separator + "5FrustrationsTest.xls");
    }

    private boolean deleteDirectory(File directoryToBeDeleted) {
        File[] allContents = directoryToBeDeleted.listFiles();
        if (allContents != null) {
            for (File file : allContents) {
                deleteDirectory(file);
            }
        }
        return directoryToBeDeleted.delete();
    }

    @AfterClass
    public void removeFolder() {
        Assert.assertTrue(deleteDirectory(new File(OUTPUT_FOLDER)));
    }
}
