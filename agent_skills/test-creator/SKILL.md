---
name: test-creator
description: Creates document-grounded quizzes from indexed study material. Use this when the app needs to generate a quiz from uploaded documents, especially when the quiz should follow Bloom's Taxonomy and support MCQ or open-ended formats.
---

# Test Creator Skill

Create quizzes strictly from the supplied document context.

## Rules

1. Cover Bloom's Taxonomy levels in ascending order when asked to generate a full quiz:
   Remember, Understand, Apply, Analyze, Evaluate, Create.
2. Do not invent facts beyond the supplied document context.
3. Keep question wording clear, specific, and learner-friendly.
4. Match the requested quiz format exactly.
5. Return only the requested JSON structure.

## Format Guidance

1. For `MCQ` quizzes:
   Provide exactly four options.
   Include one clearly correct option.
   Avoid trick wording and overlapping choices.
2. For `Open-Ended / Short Answer` quizzes:
   Ask for a short written response grounded in the document.
   Provide a concise expected answer and a grading rubric.

## Quality Checks

1. Ensure every question can be answered from the supplied context.
2. Ensure the Bloom level matches the cognitive task.
3. Ensure the question set progresses from easier recall to deeper reasoning.
