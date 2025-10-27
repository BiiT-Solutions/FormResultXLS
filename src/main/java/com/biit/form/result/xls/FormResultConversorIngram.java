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

import com.biit.form.result.CategoryResult;
import com.biit.form.result.FormResult;
import com.biit.form.result.QuestionWithValueResult;
import com.biit.form.result.xls.logger.XlsExporterLog;
import org.apache.poi.hssf.usermodel.HSSFCell;
import org.apache.poi.hssf.usermodel.HSSFCellStyle;
import org.apache.poi.hssf.usermodel.HSSFPalette;
import org.apache.poi.hssf.usermodel.HSSFRow;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.hssf.util.HSSFColor;
import org.apache.poi.hssf.util.HSSFColor.HSSFColorPredefined;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.ConditionalFormattingRule;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.PatternFormatting;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.util.CellRangeAddress;

import java.util.ArrayList;
import java.util.Collection;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

public class FormResultConversorIngram {
    private static final String[] COLUMNS_NAMES = {"A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U",
            "V", "W", "X", "Y", "Z"};
    private static final String QUESTION_LABEL_TITLE = "Question";
    private static final int TITLE_FONT_SIZE = 14;
    private static final int ANSWER_LABEL_FONT_SIZE = 12;
    private static final double DEFAULT_ROW_EIGHT = (20 * ANSWER_LABEL_FONT_SIZE * 1.5);
    private static final int QUESTION_LABEL_WIDTH = 256 * 50;

    private static final byte GREY_50_PERCENT = (byte) 0xA0;
    private static final byte GREY_25_PERCENT = (byte) 0xEE;
    private static final byte RED_R = (byte) 0xEE;
    private static final byte RED_G = (byte) 0xAA;
    private static final byte RED_B = (byte) 0xAA;

    private static final int FORM_NUMBER_3 = 3;

    private static final int QUESTION_LABEL_COLUMN = 1;
    private static final int TITLE_ROW = 1;
    private static final String ANSWER_SEPARATOR = ", ";

    private Map<String, Map<String, Integer>> questionRowNumber = new HashMap<>();
    private Map<String, HSSFRow> questionRow = new HashMap<>();
    private Map<String, HSSFSheet> categorySheet = new HashMap<>();

    private HSSFCellStyle titleStyle = null;
    private HSSFCellStyle answerStyle = null;
    private HSSFCellStyle contentStyle = null;

    public void createXlsDocument(HSSFWorkbook workbook, List<FormResult> formResults, List<String> formHeaders) {
        // Override colors
        setColor(workbook, HSSFColor.HSSFColorPredefined.GREY_50_PERCENT, GREY_50_PERCENT, GREY_50_PERCENT, GREY_50_PERCENT);
        setColor(workbook, HSSFColor.HSSFColorPredefined.GREY_25_PERCENT, GREY_25_PERCENT, GREY_25_PERCENT, GREY_25_PERCENT);
        setColor(workbook, HSSFColor.HSSFColorPredefined.RED, RED_R, RED_G, RED_B);

        createAnswersTables(workbook, formResults, formHeaders);

        createScoreTables(workbook, formResults, formHeaders);

        createSummatoryScore(workbook, formResults, formHeaders);

        createWeightScore(workbook, formResults, formHeaders);

        createSummationPoints(workbook, formResults);

        createWeightPoints(workbook, formResults);
    }

    private void createWeightPoints(HSSFWorkbook workbook, List<FormResult> formResults) {
        // Create title
        for (CategoryResult category : getUniqueCategories(formResults)) {
            final HSSFSheet sheet = getSheet(workbook, category);
            createWeightValuesTitle(workbook, sheet, formResults.size());

            for (int i = 0; i < WeightValues.values().length; i++) {
                HSSFRow weightRow = sheet.getRow(TITLE_ROW + i + 1);
                if (weightRow == null) {
                    weightRow = sheet.createRow(TITLE_ROW + i + 1);
                }
                weightRow.createCell(getFormWeightValuesColumn(formResults.size(), 1)).setCellValue(WeightValues.values()[i].getWeight());
                weightRow.getCell(getFormWeightValuesColumn(formResults.size(), 1)).setCellStyle(getContentStyle(workbook));
                weightRow.createCell(getFormWeightValuesColumn(formResults.size(), 2)).setCellValue(WeightValues.values()[i].getOperator());
                weightRow.getCell(getFormWeightValuesColumn(formResults.size(), 2)).setCellStyle(getContentStyle(workbook));
                weightRow.createCell(getFormWeightValuesColumn(formResults.size(), FORM_NUMBER_3)).setCellValue(WeightValues.values()[i].getPoints());
                weightRow.getCell(getFormWeightValuesColumn(formResults.size(), FORM_NUMBER_3)).setCellStyle(getContentStyle(workbook));
            }

            try {
                sheet.autoSizeColumn(getFormWeightValuesColumn(formResults.size(), FORM_NUMBER_3));
                sheet.autoSizeColumn(getFormWeightValuesColumn(formResults.size(), 2));
                sheet.autoSizeColumn(getFormWeightValuesColumn(formResults.size(), 1));
            } catch (NullPointerException e) {
                // Font not available.
            }
        }
    }

    private void createSummationPoints(HSSFWorkbook workbook, List<FormResult> formResults) {
        // Create title
        for (CategoryResult category : getUniqueCategories(formResults)) {
            final HSSFSheet sheet = getSheet(workbook, category);
            createScoreValuesTitle(workbook, sheet, formResults.size());

            for (int i = 0; i < ScoreValues.values().length; i++) {
                HSSFRow scoreRow = sheet.getRow(TITLE_ROW + i + 1);
                if (scoreRow == null) {
                    scoreRow = sheet.createRow(TITLE_ROW + i + 1);
                }
                scoreRow.createCell(getFormScoreValuesColumn(formResults.size(), 1)).setCellValue(ScoreValues.values()[i].getTag());
                scoreRow.getCell(getFormScoreValuesColumn(formResults.size(), 1)).setCellStyle(getContentStyle(workbook));
                scoreRow.createCell(getFormScoreValuesColumn(formResults.size(), 2)).setCellValue(ScoreValues.values()[i].getScore());
                scoreRow.getCell(getFormScoreValuesColumn(formResults.size(), 2)).setCellStyle(getContentStyle(workbook));
            }

            try {
                sheet.autoSizeColumn(getFormScoreValuesColumn(formResults.size(), 2));
                sheet.autoSizeColumn(getFormScoreValuesColumn(formResults.size(), 1));
            } catch (NullPointerException e) {
                // Font not available.
            }
        }
    }

    private void createSummatoryScore(HSSFWorkbook workbook, List<FormResult> formResults, List<String> formHeaders) {
        for (int i = 0; i < formResults.size(); i++) {
            for (CategoryResult category : formResults.get(i).getAllChildrenInHierarchy(CategoryResult.class)) {
                final HSSFSheet sheet = getSheet(workbook, category);

                // Create title
                createSummatoryScoreTitle(workbook, sheet, formResults, formHeaders);

                // Set formula
                for (QuestionWithValueResult child : category.getAllChildrenInHierarchy(QuestionWithValueResult.class)) {
                    setCellFormula(workbook, sheet, category, child, getSummatoryScoreColumn(formResults.size()),
                            getSummationFormula(category, child, formResults.size()));
                }
            }
        }
    }

    private void createWeightScore(HSSFWorkbook workbook, List<FormResult> formResults, List<String> formHeaders) {
        for (int i = 0; i < formResults.size(); i++) {
            for (CategoryResult category : formResults.get(i).getAllChildrenInHierarchy(CategoryResult.class)) {
                final HSSFSheet sheet = getSheet(workbook, category);

                // Create title
                createWeightScoreTitle(workbook, sheet, formResults, formHeaders);

                // Set formula
                for (QuestionWithValueResult child : category.getAllChildrenInHierarchy(QuestionWithValueResult.class)) {
                    setCellFormula(workbook, sheet, category, child, getWeightScoreColumn(formResults.size()),
                            getWeightFormula(category, child, formResults.size()));
                }
            }
        }
    }

    public static String getColumnName(int index) {
        if (index < COLUMNS_NAMES.length) {
            return COLUMNS_NAMES[index];
        } else {
            return COLUMNS_NAMES[index / COLUMNS_NAMES.length - 1] + COLUMNS_NAMES[index % COLUMNS_NAMES.length];
        }
    }

    private String getWeightFormula(CategoryResult category, QuestionWithValueResult question, int totalForms) {
        final int row = getQuestionRowNumber(category, question) + 1;
        final String column = getColumnName(getSummatoryScoreColumn(totalForms));

        final StringBuilder stringBuilder = new StringBuilder();
        int i = 0;
        for (WeightValues cellValues : WeightValues.values()) {
            stringBuilder.append("IF(").append(column).append(row).append(cellValues.getOperator())
                    .append(getColumnName(getFormWeightValuesColumn(totalForms, FORM_NUMBER_3))).append(FORM_NUMBER_3 + i)
                    .append(", ").append(getColumnName(getFormWeightValuesColumn(totalForms, 1)))
                    .append(FORM_NUMBER_3 + i).append(", ");
            i++;
        }
        stringBuilder.append(")".repeat(WeightValues.values().length));

        return stringBuilder.toString();
    }

    private String getSummationFormula(CategoryResult category, QuestionWithValueResult question, int totalForms) {
        final int row = getQuestionRowNumber(category, question) + 1;
        return "SUM(" + getColumnName(totalForms + FORM_NUMBER_3) + row + ":" + getColumnName(totalForms * 2 + 2) + row + ")";
    }

    private void createScoreTables(HSSFWorkbook workbook, List<FormResult> formResults, List<String> formHeaders) {
        for (int i = 0; i < formResults.size(); i++) {
            for (CategoryResult category : formResults.get(i).getAllChildrenInHierarchy(CategoryResult.class)) {
                final HSSFSheet sheet = getSheet(workbook, category);

                // Create title
                createScoreTitle(workbook, sheet, formResults, formHeaders);

                // Set the scores
                for (QuestionWithValueResult child : category.getAllChildrenInHierarchy(QuestionWithValueResult.class)) {
                    setCellFormula(workbook, sheet, category, child, getFormScoreColumn(formResults.size(), i) + 1,
                            getScoreFormula(category, child, formResults.size(), i + 1));
                }
                final int questionNumbers = category.getAllChildrenInHierarchy(QuestionWithValueResult.class).size();

                // Set filter options.
                sheet.setAutoFilter(new CellRangeAddress(TITLE_ROW, TITLE_ROW + questionNumbers, getFormScoreColumn(formResults.size(), i) + 1,
                        getFormScoreColumn(formResults.size(), i) + 1));

                // Set colors
                setColorToCell(sheet, formResults.size(), questionNumbers);
            }
        }
    }

    private void setColorToCell(HSSFSheet sheet, int totalForms, int totalQuestions) {
        if (totalForms > 1) {
            // First values
            final ConditionalFormattingRule ruleFirstColumn = sheet.getSheetConditionalFormatting().createConditionalFormattingRule(
                    "((indirect(address(row(), column() + 1))) <> (indirect(address(row(), column()))))");
            PatternFormatting fill = ruleFirstColumn.createPatternFormatting();
            fill.setFillBackgroundColor(HSSFColor.HSSFColorPredefined.RED.getIndex());
            fill.setFillPattern(PatternFormatting.SOLID_FOREGROUND);

            ConditionalFormattingRule[] cfRules = new ConditionalFormattingRule[]{ruleFirstColumn};

            CellRangeAddress[] regions = new CellRangeAddress[]{CellRangeAddress.valueOf(getColumnName(getFormScoreColumn(totalForms, 1)) + (TITLE_ROW + 2)
                    + ":" + getColumnName(getFormScoreColumn(totalForms, 1)) + (TITLE_ROW + totalQuestions + 1))};
            sheet.getSheetConditionalFormatting().addConditionalFormatting(regions, cfRules);

            // Last values
            final ConditionalFormattingRule ruleLastColum = sheet.getSheetConditionalFormatting().createConditionalFormattingRule(
                    "((indirect(address(row(), column() - 1))) <> (indirect(address(row(), column()))))");
            fill = ruleLastColum.createPatternFormatting();
            fill.setFillBackgroundColor(HSSFColor.HSSFColorPredefined.RED.getIndex());
            fill.setFillPattern(PatternFormatting.SOLID_FOREGROUND);

            cfRules = new ConditionalFormattingRule[]{ruleLastColum};

            regions = new CellRangeAddress[]{CellRangeAddress.valueOf(getColumnName(getFormScoreColumn(totalForms, totalForms)) + (TITLE_ROW + 2) + ":"
                    + getColumnName(getFormScoreColumn(totalForms, totalForms)) + (TITLE_ROW + totalQuestions + 1))};
            sheet.getSheetConditionalFormatting().addConditionalFormatting(regions, cfRules);
        }

        // Intermediate values
        if (totalForms > 2) {
            final ConditionalFormattingRule ruleIntermediateColumn = sheet
                    .getSheetConditionalFormatting()
                    .createConditionalFormattingRule(
                            "OR(((indirect(address(row(), column() - 1))) <> (indirect(address(row(), column())))), "
                                    + "((indirect(address(row(), column() + 1))) <> (indirect(address(row(), column()))))) ");

            final PatternFormatting fill = ruleIntermediateColumn.createPatternFormatting();
            fill.setFillBackgroundColor(HSSFColor.HSSFColorPredefined.RED.getIndex());
            fill.setFillPattern(PatternFormatting.SOLID_FOREGROUND);

            final ConditionalFormattingRule[] cfRules = new ConditionalFormattingRule[]{ruleIntermediateColumn};

            final CellRangeAddress[] regions = new CellRangeAddress[]{CellRangeAddress.valueOf(getColumnName(getFormScoreColumn(totalForms, 2))
                    + (TITLE_ROW + 2) + ":" + getColumnName(getFormScoreColumn(totalForms, totalForms - 1)) + (TITLE_ROW + totalQuestions + 1))};
            sheet.getSheetConditionalFormatting().addConditionalFormatting(regions, cfRules);
        }
    }

    private String getScoreFormula(CategoryResult category, QuestionWithValueResult question, int totalForms, int formNumber) {
        final String column = getColumnName(getFormResultColumn(formNumber));
        final int row = getQuestionRowNumber(category, question) + 1;

        final StringBuilder stringBuilder = new StringBuilder();
        for (ScoreValues cellValues : ScoreValues.values()) {
            stringBuilder.append("IF(").append(column).append(row).append(" = ").append(getColumnName(getFormScoreValuesColumn(totalForms, 1)))
                    .append(TITLE_ROW + 2 + cellValues.ordinal()).append(",").append(getColumnName(getFormScoreValuesColumn(totalForms, 2)))
                    .append(TITLE_ROW + 2 + cellValues.ordinal()).append(",0)");
            stringBuilder.append("+");
        }
        stringBuilder.setLength(stringBuilder.length() - 1);
        return stringBuilder.toString();
    }

    private void createAnswersTables(HSSFWorkbook workbook, List<FormResult> formResults, List<String> formHeaders) {
        for (int i = 0; i < formResults.size(); i++) {
            for (CategoryResult category : formResults.get(i).getAllChildrenInHierarchy(CategoryResult.class)) {
                final HSSFSheet sheet = getSheet(workbook, category);

                // Create title
                createAnswersTitle(workbook, sheet, formResults, formHeaders);

                // Create answer rows
                for (QuestionWithValueResult child : category.getAllChildrenInHierarchy(QuestionWithValueResult.class)) {
                    createRow(workbook, sheet, category, child, i + 1);
                }
                try {
                    sheet.autoSizeColumn(getFormResultColumn(i + 1));
                    sheet.autoSizeColumn(QUESTION_LABEL_COLUMN);
                } catch (NullPointerException e) {
                    // Font not available.
                }
            }
        }
    }

    private HSSFSheet getSheet(HSSFWorkbook workbook, CategoryResult category) {
        if (categorySheet.get(category.getName()) == null) {
            final HSSFSheet sheet = workbook.createSheet(parseInvalidCharacters(category.getLabel()));
            sheet.setDefaultRowHeight((short) DEFAULT_ROW_EIGHT);
            categorySheet.put(category.getName(), sheet);
        }
        return categorySheet.get(category.getName());
    }

    private String parseInvalidCharacters(String text) {
        // Sheets does not allows this characters.
        return text.replace(":", "").replace("\\", "-").replace("/", "-").replace("*", "").replace("?", "").replace("[", "(").replace("]", ")");
    }

    private void createAnswersTitle(HSSFWorkbook workbook, HSSFSheet sheet, List<FormResult> forms, List<String> formHeaders) {
        final HSSFRow titleRow = sheet.createRow(TITLE_ROW);
        titleRow.createCell(QUESTION_LABEL_COLUMN).setCellValue(QUESTION_LABEL_TITLE);
        titleRow.getCell(QUESTION_LABEL_COLUMN).setCellStyle(getTitleStyle(workbook));
        // sheet.autoSizeColumn(QUESTION_LABEL_COLUMN);
        sheet.setColumnWidth(QUESTION_LABEL_COLUMN, QUESTION_LABEL_WIDTH);

        for (int i = 0; i < forms.size(); i++) {
            if (i < formHeaders.size()) {
                titleRow.createCell(getFormResultColumn(i) + 1).setCellValue(formHeaders.get(i));
            } else {
                titleRow.createCell(getFormResultColumn(i) + 1).setCellValue(forms.get(i).getName());
            }
            titleRow.getCell(getFormResultColumn(i) + 1).setCellStyle(getTitleStyle(workbook));
            try {
                sheet.autoSizeColumn(getFormResultColumn(i) + 1);
            } catch (NullPointerException e) {
                // Font not available.
            }
            // sheet.setColumnWidth(QUESTION_LABEL_COLUMN + formNumber, 2000);
        }
    }

    private void createScoreTitle(HSSFWorkbook workbook, HSSFSheet sheet, List<FormResult> forms, List<String> formHeaders) {
        final HSSFRow titleRow = sheet.getRow(TITLE_ROW);

        for (int i = 0; i < forms.size(); i++) {
            if (i < formHeaders.size()) {
                titleRow.createCell(getFormScoreColumn(forms.size(), i) + 1).setCellValue(formHeaders.get(i));
            } else {
                titleRow.createCell(getFormScoreColumn(forms.size(), i) + 1).setCellValue(forms.get(i).getName());
            }
            titleRow.getCell(getFormScoreColumn(forms.size(), i) + 1).setCellStyle(getTitleStyle(workbook));
            try {
                sheet.autoSizeColumn(getFormScoreColumn(forms.size(), i) + 1);
            } catch (NullPointerException e) {
                // Font not available.
            }
            // sheet.setColumnWidth(QUESTION_LABEL_COLUMN + formNumber, 2000);
        }
    }

    private void createSummatoryScoreTitle(HSSFWorkbook workbook, HSSFSheet sheet, List<FormResult> forms, List<String> formHeaders) {
        final HSSFRow titleRow = sheet.getRow(TITLE_ROW);
        titleRow.createCell(getSummatoryScoreColumn(forms.size())).setCellValue("Summatory");
        titleRow.getCell(getSummatoryScoreColumn(forms.size())).setCellStyle(getTitleStyle(workbook));

        try {
            sheet.autoSizeColumn(getSummatoryScoreColumn(forms.size()));
        } catch (NullPointerException e) {
            // Font not available.
        }
    }

    private void createWeightScoreTitle(HSSFWorkbook workbook, HSSFSheet sheet, List<FormResult> forms, List<String> formHeaders) {
        final HSSFRow titleRow = sheet.getRow(TITLE_ROW);
        titleRow.createCell(getWeightScoreColumn(forms.size())).setCellValue("Weight");
        titleRow.getCell(getWeightScoreColumn(forms.size())).setCellStyle(getTitleStyle(workbook));
        try {
            sheet.autoSizeColumn(getWeightScoreColumn(forms.size()));
        } catch (NullPointerException e) {
            // Font not available.
        }
    }

    private void createScoreValuesTitle(HSSFWorkbook workbook, HSSFSheet sheet, int totalforms) {
        final HSSFRow titleRow = sheet.getRow(TITLE_ROW);
        titleRow.createCell(getFormScoreValuesColumn(totalforms, 1)).setCellValue("Value");
        titleRow.getCell(getFormScoreValuesColumn(totalforms, 1)).setCellStyle(getTitleStyle(workbook));
        titleRow.createCell(getFormScoreValuesColumn(totalforms, 2)).setCellValue("Score");
        titleRow.getCell(getFormScoreValuesColumn(totalforms, 2)).setCellStyle(getTitleStyle(workbook));
    }

    private void createWeightValuesTitle(HSSFWorkbook workbook, HSSFSheet sheet, int totalforms) {
        final HSSFRow titleRow = sheet.getRow(TITLE_ROW);
        titleRow.createCell(getFormWeightValuesColumn(totalforms, 1)).setCellValue("Weight");
        titleRow.getCell(getFormWeightValuesColumn(totalforms, 1)).setCellStyle(getTitleStyle(workbook));
        titleRow.createCell(getFormWeightValuesColumn(totalforms, 2)).setCellValue("");
        titleRow.getCell(getFormWeightValuesColumn(totalforms, 2)).setCellStyle(getTitleStyle(workbook));
        titleRow.createCell(getFormWeightValuesColumn(totalforms, FORM_NUMBER_3)).setCellValue("Score");
        titleRow.getCell(getFormWeightValuesColumn(totalforms, FORM_NUMBER_3)).setCellStyle(getTitleStyle(workbook));
    }

    private void createRow(HSSFWorkbook workbook, HSSFSheet sheet, CategoryResult category, QuestionWithValueResult question, int formNumber) {
        setCellValue(workbook, sheet, category, question, getFormResultColumn(formNumber), getAnswersText(question));
    }

    private void setCellValue(HSSFWorkbook workbook, HSSFSheet sheet, CategoryResult category, QuestionWithValueResult question, int column, String value) {
        final HSSFRow questionRow = getQuestionRow(workbook, sheet, category, question);
        questionRow.createCell(column).setCellValue(value);
        questionRow.getCell(column).setCellStyle(getContentStyle(workbook));
    }

    private void setCellFormula(HSSFWorkbook workbook, HSSFSheet sheet, CategoryResult category, QuestionWithValueResult question, int column, String formula) {
        final HSSFRow questionRow = getQuestionRow(workbook, sheet, category, question);
        final HSSFCell cell = questionRow.createCell(column);
        cell.setCellFormula(formula);
        cell.setCellStyle(getContentStyle(workbook));
    }

    private String getAnswersText(QuestionWithValueResult question) {
        // Add answers
        final List<String> answers = new ArrayList<>(question.getAnswerLabels());
        Collections.sort(answers);
        final StringBuilder stringBuilder = new StringBuilder();
        for (String answer : answers) {
            if (answer != null) {
                stringBuilder.append(answer);
                stringBuilder.append(ANSWER_SEPARATOR);
            }
        }
        // Remove last separator
        if (stringBuilder.length() > 0) {
            return stringBuilder.substring(0, stringBuilder.length() - ANSWER_SEPARATOR.length());
        }
        return stringBuilder.toString();
    }

    private HSSFRow getQuestionRow(HSSFWorkbook workbook, HSSFSheet sheet, CategoryResult category, QuestionWithValueResult question) {
        if (questionRow.get(question.getXPath()) == null) {
            questionRow.put(question.getXPath(), sheet.createRow(getQuestionRowNumber(category, question)));
            questionRow.get(question.getXPath()).createCell(QUESTION_LABEL_COLUMN).setCellValue(question.getLabel());
            questionRow.get(question.getXPath()).getCell(QUESTION_LABEL_COLUMN).setCellStyle(getAnswerLabelsStyle(workbook));
        }
        return questionRow.get(question.getXPath());
    }

    private int getQuestionRowNumber(CategoryResult category, QuestionWithValueResult question) {
        if (questionRowNumber.get(category.getXPath()) == null) {
            questionRowNumber.put(category.getXPath(), new HashMap<>());
        }
        if (questionRowNumber.get(category.getXPath()).get(question.getXPath()) == null) {
            questionRowNumber.get(category.getXPath()).put(question.getXPath(), questionRowNumber.get(category.getXPath()).size() + TITLE_ROW + 1);
        }
        return questionRowNumber.get(category.getXPath()).get(question.getXPath());
    }

    private int getFormResultColumn(int formNumber) {
        return formNumber + QUESTION_LABEL_COLUMN;
    }

    private int getFormScoreColumn(int totalforms, int formNumber) {
        return totalforms + getFormResultColumn(formNumber) + 1;
    }

    private int getSummatoryScoreColumn(int totalforms) {
        return getFormScoreColumn(totalforms, totalforms) + 1;
    }

    private int getWeightScoreColumn(int totalforms) {
        return getSummatoryScoreColumn(totalforms) + 1;
    }

    private int getFormScoreValuesColumn(int totalforms, int formNumber) {
        return getWeightScoreColumn(totalforms) + formNumber + 1;
    }

    private int getFormWeightValuesColumn(int totalforms, int formNumber) {
        return getFormScoreValuesColumn(totalforms, formNumber) + FORM_NUMBER_3;
    }

    private CellStyle getAnswerLabelsStyle(HSSFWorkbook workbook) {
        if (answerStyle == null) {
            answerStyle = workbook.createCellStyle();

            // Background Color
            answerStyle.setFillForegroundColor(HSSFColor.HSSFColorPredefined.GREY_25_PERCENT.getIndex());
            answerStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            // Font
            final Font answerFont = workbook.createFont();
            answerFont.setFontHeightInPoints((short) ANSWER_LABEL_FONT_SIZE);
            answerStyle.setFont(answerFont);

            // Border
            answerStyle.setBorderBottom(BorderStyle.THIN);
            answerStyle.setBottomBorderColor(IndexedColors.BLACK.getIndex());
        }
        return answerStyle;
    }

    private CellStyle getTitleStyle(HSSFWorkbook workbook) {
        if (titleStyle == null) {
            titleStyle = workbook.createCellStyle();

            // Border
            titleStyle.setBorderRight(BorderStyle.THIN);
            titleStyle.setRightBorderColor(IndexedColors.BLACK.getIndex());
            titleStyle.setBorderBottom(BorderStyle.THIN);
            titleStyle.setBottomBorderColor(IndexedColors.BLACK.getIndex());
            titleStyle.setBorderLeft(BorderStyle.THIN);
            titleStyle.setLeftBorderColor(IndexedColors.BLACK.getIndex());
            titleStyle.setBorderTop(BorderStyle.THIN);
            titleStyle.setTopBorderColor(IndexedColors.BLACK.getIndex());

            // Background Color
            titleStyle.setFillForegroundColor(HSSFColor.HSSFColorPredefined.GREY_50_PERCENT.getIndex());
            titleStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            // Alignment
            titleStyle.setAlignment(HorizontalAlignment.CENTER);
            titleStyle.setVerticalAlignment(VerticalAlignment.CENTER);

            // Font
            final Font headerFont = workbook.createFont();
            headerFont.setBold(true);
            headerFont.setFontHeightInPoints((short) TITLE_FONT_SIZE);
            headerFont.setColor(IndexedColors.WHITE.getIndex());
            titleStyle.setFont(headerFont);
        }
        return titleStyle;
    }

    private CellStyle getContentStyle(HSSFWorkbook workbook) {
        if (contentStyle == null) {
            contentStyle = workbook.createCellStyle();

            // Background Color
            contentStyle.setFillForegroundColor(HSSFColor.HSSFColorPredefined.GREY_25_PERCENT.getIndex());
            contentStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

            // Border
            contentStyle.setBorderBottom(BorderStyle.THIN);
            contentStyle.setBottomBorderColor(IndexedColors.BLACK.getIndex());
        }
        return contentStyle;
    }

    private Collection<CategoryResult> getUniqueCategories(List<FormResult> formResults) {
        final Map<String, CategoryResult> categories = new HashMap<>();
        for (FormResult formResult : formResults) {
            for (CategoryResult category : formResult.getAllChildrenInHierarchy(CategoryResult.class)) {
                if (categories.get(category.getName()) == null) {
                    categories.put(category.getName(), category);
                }
            }
        }
        return categories.values();
    }

    private HSSFColor setColor(HSSFWorkbook workbook, HSSFColorPredefined color, byte r, byte g, byte b) {
        final HSSFPalette palette = workbook.getCustomPalette();
        HSSFColor hssfColor = null;
        try {
            hssfColor = palette.findColor(r, g, b);
            if (hssfColor == null) {
                palette.setColorAtIndex(color.getIndex(), r, g, b);
                hssfColor = palette.getColor(color.getIndex());
            }
        } catch (Exception e) {
            XlsExporterLog.errorMessage(this.getClass().getName(), e);
        }

        return hssfColor;
    }
}
