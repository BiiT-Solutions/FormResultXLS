package com.biit.form.result.xls;

public enum WeightValues {
    LOW(1, "<=", 8),

    MEDIUM(3, "<=", 16),

    HIGH(5, ">", 16);

    private final int weight;
    private final String operator;
    private final int points;

    WeightValues(int weight, String operator, int points) {
        this.weight = weight;
        this.operator = operator;
        this.points = points;
    }

    public int getWeight() {
        return weight;
    }

    public String getOperator() {
        return operator;
    }

    public int getPoints() {
        return points;
    }

}
