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
