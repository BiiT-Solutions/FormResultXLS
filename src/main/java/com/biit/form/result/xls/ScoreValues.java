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
