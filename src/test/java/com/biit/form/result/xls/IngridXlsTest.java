package com.biit.form.result.xls;

/*-
 * #%L
 * Form Result XLS Conversor
 * %%
 * Copyright (C) 2022 - 2025 BiiT Sourcing Solutions S.L.
 * %%
 * This program is free software: you can redistribute it and/or modify
 * it under the terms of the GNU Affero General Public License as published by
 * the Free Software Foundation, either version 3 of the License, or
 * (at your option) any later version.
 *
 * This program is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
 * GNU General Public License for more details.
 *
 * You should have received a copy of the GNU Affero General Public License
 * along with this program.  If not, see <http://www.gnu.org/licenses/>.
 * #L%
 */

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
public class IngridXlsTest {
    private static final String OUTPUT_FOLDER = System.getProperty("java.io.tmpdir") + File.separator + "XmlForms";
    private static final String FORM_AS_JSON = "Ingram1.json";
    private static final String FORM_AS_JSON_2 = "Ingram2.json";
    private static final String FORM_AS_JSON_3 = "Ingram3.json";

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
    public void createXlsFile() throws IOException, URISyntaxException, InvalidXlsElementException {
        // Load form from json file in resources.
        String text = new String(Files.readAllBytes(Paths.get(getClass().getClassLoader().getResource(FORM_AS_JSON).toURI())));
        FormResult form = FormResult.fromJson(text);
        Assert.assertNotNull(form);

        // Convert to xls.
        FormsAsXls xlsDocument = new FormsAsXls(form, FORM_AS_JSON);
        xlsDocument.createFile(OUTPUT_FOLDER + File.separator + "xlsTest.xls");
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
        xlsDocument.createFile(OUTPUT_FOLDER + File.separator + "multipleXlsTest.xls");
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
