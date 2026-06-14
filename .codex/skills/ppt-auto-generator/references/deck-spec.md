# Deck Spec

Use this JSON schema when preparing a deck for `scripts/build_pptx.py`.

## Top-Level Fields

- `title`: Deck title shown on the title slide.
- `subtitle`: Optional subtitle on the title slide.
- `topic`: Source topic for validation and fallback generation.
- `audience`: Target audience string.
- `minutes`: Presentation time in minutes.
- `slides`: Ordered list of content slides.

## Slide Fields

- `title`: Slide title.
- `message`: One-sentence core message.
- `visual`: Instruction for the desired visual.
- `bullets`: Optional list of short supporting points.

## Example

```json
{
  "title": "신제품 출시 전략",
  "subtitle": "마케팅 팀 주간 보고",
  "topic": "신제품 출시 전략",
  "audience": "마케팅 팀",
  "minutes": 8,
  "slides": [
    {
      "title": "출시 목표",
      "message": "이번 출시는 인지도보다 초기 전환율 확보가 우선이다.",
      "visual": "목표 지표 3개를 비교한 카드형 레이아웃",
      "bullets": [
        "첫 2주 전환율 4% 목표",
        "핵심 세그먼트 2개 집중",
        "유료 채널보다 CRM 우선"
      ]
    }
  ]
}
```
