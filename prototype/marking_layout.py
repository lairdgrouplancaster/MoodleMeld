"""Vertical layout shared by the editable and returned marking sheets (in points)."""

SCORE_TABLE_TOP = 246
MARKING_PROMPT = "Enter the scores and any feedback, then save the marked PDF."


def score_row_height(question_count: int) -> float:
    # Keep at least 100 points for feedback even on a twelve-question sheet.
    return min(43, 348 / question_count)


def total_top(question_count: int) -> float:
    return SCORE_TABLE_TOP + question_count * score_row_height(question_count) + 10
