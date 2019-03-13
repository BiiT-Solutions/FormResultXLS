package com.biit.form.result.xls;

import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.hssf.usermodel.HSSFCellStyle;
import org.apache.poi.hssf.usermodel.HSSFRow;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.hssf.util.HSSFColor;
import org.apache.poi.ss.usermodel.BorderStyle;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.VerticalAlignment;

import com.biit.form.result.FormResult;
import com.biit.form.result.QuestionWithValueResult;
import com.biit.form.result.xls.exceptions.InvalidXlsElementException;

public class FormResultConversor {
	private final static String SHEET_TITLE = "Survey";
	private final static String QUESTION_LABEL_TITLE = "Question";
	private final static int TITLE_FONT_SIZE = 14;
	private final static int ANSWER_LABEL_FONT_SIZE = 12;

	private final static int QUESTION_LABEL_COLUMN = 1;
	private final static int TITLE_ROW = 1;
	private final static String ANSWER_SEPARATOR = ", ";

	private Map<String, Integer> questionRowNumber = new HashMap<>();
	private Map<String, HSSFRow> questionRow = new HashMap<>();

	private HSSFCellStyle titleStyle = null;
	private HSSFCellStyle answerStyle = null;

	public void createXlsSheet(HSSFWorkbook workbook, List<FormResult> formResults, List<String> formHeaders) throws InvalidXlsElementException {
		HSSFSheet sheet = workbook.createSheet(SHEET_TITLE);
		sheet.setDefaultRowHeight((short) (20 * ANSWER_LABEL_FONT_SIZE * 1.5));

		// Create title
		createTitle(workbook, sheet, formResults, formHeaders);
		// Create answer rows
		for (int i = 0; i < formResults.size(); i++) {
			for (QuestionWithValueResult child : formResults.get(i).getAllChildrenInHierarchy(QuestionWithValueResult.class)) {
				createRow(workbook, sheet, child, i + 1);
			}
			try {
				sheet.autoSizeColumn(getFormResultColumn(i + 1));
			} catch (NullPointerException e) {
				// Font not available.
			}
		}

		try {
			sheet.autoSizeColumn(QUESTION_LABEL_COLUMN);
		} catch (NullPointerException e) {
			// Font not available.
		}
	}

	private void createTitle(HSSFWorkbook workbook, HSSFSheet sheet, List<FormResult> forms, List<String> formHeaders) {
		HSSFRow titleRow = sheet.createRow(TITLE_ROW);
		titleRow.createCell(QUESTION_LABEL_COLUMN).setCellValue(QUESTION_LABEL_TITLE);
		titleRow.getCell(QUESTION_LABEL_COLUMN).setCellStyle(getTitleStyle(workbook));
		// sheet.autoSizeColumn(QUESTION_LABEL_COLUMN);
		sheet.setColumnWidth(QUESTION_LABEL_COLUMN, 256 * 50);

		for (int i = 0; i < forms.size(); i++) {
			if (i < formHeaders.size()) {
				titleRow.createCell(QUESTION_LABEL_COLUMN + i + 1).setCellValue(formHeaders.get(i));
			} else {
				titleRow.createCell(QUESTION_LABEL_COLUMN + i + 1).setCellValue(forms.get(i).getName());
			}
			titleRow.getCell(QUESTION_LABEL_COLUMN + i + 1).setCellStyle(getTitleStyle(workbook));
			try {
				sheet.autoSizeColumn(QUESTION_LABEL_COLUMN + i + 1);
			} catch (NullPointerException e) {
				// Font not available.
			}
			// sheet.setColumnWidth(QUESTION_LABEL_COLUMN + formNumber, 2000);
		}
	}

	private void createRow(HSSFWorkbook workbook, HSSFSheet sheet, QuestionWithValueResult question, int formNumber) {
		HSSFRow questionRow = getQuestionRow(workbook, sheet, question);
		questionRow.createCell(getFormResultColumn(formNumber)).setCellValue(getAnswersText(question));
	}

	private String getAnswersText(QuestionWithValueResult question) {
		// Add answers
		List<String> answers = new ArrayList<>(question.getQuestionValues());
		Collections.sort(answers);
		StringBuilder stringBuilder = new StringBuilder();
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

	private HSSFRow getQuestionRow(HSSFWorkbook workbook, HSSFSheet sheet, QuestionWithValueResult question) {
		if (questionRow.get(question.getXPath()) == null) {
			questionRow.put(question.getXPath(), sheet.createRow(getQuestionRowNumber(question)));
			questionRow.get(question.getXPath()).createCell(QUESTION_LABEL_COLUMN).setCellValue(question.getLabel());
			questionRow.get(question.getXPath()).getCell(QUESTION_LABEL_COLUMN).setCellStyle(getAnswerLabelsStyle(workbook));
		}
		return questionRow.get(question.getXPath());
	}

	private int getQuestionRowNumber(QuestionWithValueResult question) {
		if (questionRowNumber.get(question.getXPath()) == null) {
			questionRowNumber.put(question.getXPath(), questionRowNumber.size() + TITLE_ROW + 1);
		}
		return questionRowNumber.get(question.getXPath());
	}

	private int getFormResultColumn(int formNumber) {
		return formNumber + QUESTION_LABEL_COLUMN;
	}

	private CellStyle getAnswerLabelsStyle(HSSFWorkbook workbook) {
		if (answerStyle == null) {
			answerStyle = workbook.createCellStyle();

			// Font
			Font answerFont = workbook.createFont();
			answerFont.setFontHeightInPoints((short) ANSWER_LABEL_FONT_SIZE);
			answerStyle.setFont(answerFont);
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
			titleStyle.setFillForegroundColor(HSSFColor.HSSFColorPredefined.LIGHT_BLUE.getIndex());
			titleStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);

			// Alignment
			titleStyle.setAlignment(HorizontalAlignment.CENTER);
			titleStyle.setVerticalAlignment(VerticalAlignment.CENTER);

			// Font
			Font headerFont = workbook.createFont();
			headerFont.setBold(true);
			headerFont.setFontHeightInPoints((short) TITLE_FONT_SIZE);
			headerFont.setColor(IndexedColors.WHITE.getIndex());
			titleStyle.setFont(headerFont);
		}
		return titleStyle;
	}
}
