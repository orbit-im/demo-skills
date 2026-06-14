---
name: ppt-auto-generator
description: Generate presentation outlines and finished .pptx slide decks from a presentation topic, target audience, and presentation duration. Use when Codex is asked to make slides, build a deck, or draft presentation materials, especially requests like "PPT 만들어줘", "발표자료 작성해줘", "슬라이드 만들어줘", or when the user provides 발표 주제, 청중, 발표 시간 and expects slide-by-slide titles, key messages, visual directions, self-check validation, and a real .pptx output file.
---

# PPT Auto Generator

## Overview

Build a presentation in two stages: decide the slide structure first, then render the deck into a `.pptx` file with the bundled script. Always include each slide's title, key message, and visual direction in the planning step before generating the file.

## Workflow

1. Extract or confirm three required inputs:
   - presentation topic
   - target audience
   - presentation duration in minutes
2. Estimate deck size with a practical rule:
   - under 5 minutes: 4-5 slides plus title
   - 5-10 minutes: 6-8 slides plus title
   - 10-20 minutes: 8-12 slides plus title
   - over 20 minutes: group content into sections and avoid more than 15 content slides unless the user explicitly wants detail
3. Draft the slide plan in chat before file generation. For every slide, include:
   - `title`
   - `key message`
   - `visual direction`
   - optional `bullets` when the slide needs supporting points
4. Validate the plan with [references/checklist.md](references/checklist.md).
5. Save the deck spec as JSON and run `scripts/build_pptx.py` to create the `.pptx`.
6. Report the output path and any checklist warnings that remain.

## Response Pattern

When the user asks for a deck, produce this structure:

1. One-line framing of the audience and presentation goal.
2. Slide-by-slide outline.
3. Checklist result.
4. Generated file path.

Use concise, presenter-ready language. Prefer one core message per slide.

## Deck Spec

Write a JSON file that matches [references/deck-spec.md](references/deck-spec.md). Use full manual slide specs when quality matters. Use automatic outline mode only when the user gives minimal input and wants a fast first draft.

Recommended workflow:

```json
{
  "title": "AI 도입 실행 계획",
  "subtitle": "영업 조직 대상 10분 발표",
  "topic": "AI 도입 실행 계획",
  "audience": "영업 조직 리더",
  "minutes": 10,
  "slides": [
    {
      "title": "왜 지금 AI인가",
      "message": "AI 도입은 생산성 실험이 아니라 영업 속도와 정확도를 동시에 개선하는 운영 과제다.",
      "visual": "현재 영업 프로세스와 AI 보강 지점을 표시한 3단계 흐름도"
    }
  ]
}
```

## Commands

Render from a prepared JSON spec:

```bash
python3 .codex/skills/ppt-auto-generator/scripts/build_pptx.py \
  --spec deck-spec.json \
  --output ai-sales-plan.pptx
```

Render a quick first draft from only topic, audience, and duration:

```bash
python3 .codex/skills/ppt-auto-generator/scripts/build_pptx.py \
  --topic "AI 도입 실행 계획" \
  --audience "영업 조직 리더" \
  --minutes 10 \
  --output ai-sales-plan.pptx
```

Write a checklist report alongside the deck:

```bash
python3 .codex/skills/ppt-auto-generator/scripts/build_pptx.py \
  --spec deck-spec.json \
  --output ai-sales-plan.pptx \
  --check-report ai-sales-plan.checklist.md
```

## Quality Bar

Keep the outline audience-specific. Do not produce generic "introduction, body, conclusion" slides without topic detail unless the user explicitly wants a generic template.

Prefer these slide roles:
- decision framing
- problem or current state
- proposed approach
- evidence or example
- risk or consideration
- next step or call to action

Avoid these failure modes:
- too many slides for the allotted time
- multiple unrelated messages on one slide
- visuals that repeat the spoken sentence without adding structure
- final decks with no action slide or no conclusion

## Validation

Always apply [references/checklist.md](references/checklist.md) before handing off the deck. If the user wants speed over polish, say which checks were skipped.
