package com.biit.form.result.xls;

public enum ScoreValues {
    HIGH("High", "H", 4),

    MEDIUM("Medium", "M", 2),

    LOW("Low", "L", 1),

    NOT_APPLICABLE("Not applicable", "N/A", 0);

    private final int score;

    private final String abbreviature;

    private final String tag;

    ScoreValues(String tag, String abbreviature, int score) {
        this.score = score;
        this.tag = tag;
        this.abbreviature = abbreviature;
    }

    public int getScore() {
        return score;
    }

    public String getAbbreviature() {
        return abbreviature;
    }

    public String getTag() {
        return tag;
    }
}
