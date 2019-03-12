package com.biit.form.result.xls;

import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.hssf.usermodel.HSSFRow;
import org.apache.poi.hssf.usermodel.HSSFSheet;

import com.biit.form.result.FormResult;
import com.biit.form.result.QuestionWithValueResult;
import com.biit.form.result.xls.exceptions.InvalidElementException;

public class FormResultConversor {
	private final static int QUESTION_LABEL = 1;
	private final static String ANSWER_SEPARATOR = ", ";

	private static Map<String, Integer> questionRowNumber = new HashMap<>();
	private static Map<String, HSSFRow> questionRow = new HashMap<>();

	public static void createElementPdfStructure(HSSFSheet sheet, FormResult form, int formNumber) throws InvalidElementException {
		for (QuestionWithValueResult child : form.getAllChildrenInHierarchy(QuestionWithValueResult.class)) {
			createRow(sheet, child, formNumber);
		}
	}

	private static void createRow(HSSFSheet sheet, QuestionWithValueResult question, int formNumber) {
		HSSFRow questionRow = getQuestionRow(sheet, question);
		questionRow.createCell(getFormResultColumn(formNumber)).setCellValue(getAnswersText(question));
	}

	private static String getAnswersText(QuestionWithValueResult question) {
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

	private static HSSFRow getQuestionRow(HSSFSheet sheet, QuestionWithValueResult question) {
		if (questionRow.get(question.getXPath()) == null) {
			questionRow.put(question.getXPath(), sheet.createRow(getQuestionRowNumber(question)));
			questionRow.get(question.getXPath()).createCell(QUESTION_LABEL).setCellValue(question.getLabel());
		}
		return questionRow.get(question.getXPath());
	}

	private static int getQuestionRowNumber(QuestionWithValueResult question) {
		if (questionRowNumber.get(question.getXPath()) == null) {
			questionRowNumber.put(question.getXPath(), questionRowNumber.size() + 1);
		}
		return questionRowNumber.get(question.getXPath());
	}

	public static int getFormResultColumn(int formNumber) {
		return formNumber + QUESTION_LABEL + 1;
	}

}
