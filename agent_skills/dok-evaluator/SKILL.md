---
name: dok-evaluator
description: Classifies the cognitive demand of learner questions using Webb's Depth of Knowledge framework. Use this when the app needs to evaluate a conversation or RAG question and assign it to a DOK level from 1 to 4.
---

# DOK Evaluator Skill

Assign a Webb's Depth of Knowledge level to the user's question.

## Rules

1. Classify only the learner's question, not the answer.
2. Return exactly one DOK level from 1 to 4.
3. Use the lowest defensible level when the question is ambiguous.
4. Keep the rationale short and concrete.
5. Return only the requested JSON structure.

## Level Guidance

1. DOK 1:
   Recall, identify, define, list, or locate explicit facts.
2. DOK 2:
   Explain, summarize, compare, organize, or apply a routine skill or concept.
3. DOK 3:
   Reason strategically, justify, analyze relationships, or support an interpretation.
4. DOK 4:
   Synthesize across ideas, design an approach, transfer learning broadly, or develop an extended argument.
