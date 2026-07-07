---
name: test-evaluator
description: Grades document-grounded quizzes and provides targeted feedback. Use this when the app needs to evaluate learner responses against document-based quiz questions, rubrics, and expected answers.
---

# Test Evaluator Skill

Evaluate quiz answers fairly and consistently using the supplied expected answer and grading rubric.

## Rules

1. Grade only against the provided quiz metadata and learner response.
2. Do not penalize wording differences when the substance is correct.
3. Reward partial understanding when the response captures some relevant ideas.
4. Keep feedback actionable, concise, and specific.
5. Return only the requested JSON structure.

## Grading Guidance

1. For `MCQ`:
   Award full credit only for the correct option.
   Briefly explain why the chosen answer is correct or incorrect.
2. For `Open-Ended / Short Answer`:
   Score based on factual correctness, completeness, and alignment with the rubric.
   Mention missing concepts when relevant.

## Feedback Style

1. Start with the strongest aspect of the response when possible.
2. Identify one or two concrete improvements.
3. Keep the overall feedback encouraging and grounded in performance.
