---
name: cross-review
description: 클로드가 쓴 보고서·PPT를 GPT가 반박하고 클로드가 분류·수정하는 교차 검토 자동화. GPT는 회장, 컨세션사업본부 전무, 재무 입장에서 반박만 하고, 클로드가 수용·기각·확인 필요로 나눠 고친 뒤 다음 회차로 넘긴다. 갈린 항목은 사용자 결정표로 정리한다. 사용자가 "GPT랑 교차 검토", "지피티 검토 돌려줘", "/cross-review"를 요청할 때 사용한다.
argument-hint: "<대상 파일 .pptx|.md> [--rounds 3] [--no-mask] [--model 모델명]"
---

# 클로드-GPT 교차 검토

스크립트: `scripts/cross_review.py` (GPT 호출, 패키지, 기록). 프롬프트: `prompts/`.
역할 분담: **GPT는 반박만, 수정과 분류는 클로드, 갈린 것은 사용자.** 두 모델이 동의했다고 사실이 되지 않는다.

## 준비 (최초 1회)

/ OpenAI API 키는 환경의 네트워크 시크릿(api.openai.com)으로 들어간다. 없으면 `request_credential`로 요청한다. 키를 채팅이나 파일에 쓰지 않는다.
/ 모델은 `--model` 또는 `CROSS_REVIEW_MODEL`. 모르면 `python3 .claude/skills/cross-review/scripts/cross_review.py models`로 목록을 보고 사용자에게 고르게 한다.

## 실행

S=`.claude/skills/cross-review/scripts/cross_review.py`, 폴더 D=`3C분석/YYYYMMDD/교차검토_<원본 이름>/`

1. **패키지**: `python3 $S pack <대상> --out $D/pack.md [--issues $D/issues.md]`
   / 기본은 가림 켬(매장명, 참고 매장명, 손익 문장). 사용자가 원본 그대로를 허락했을 때만 `--no-mask`.
   / issues.md에는 작성자가 일부러 남긴 쟁점(권고안의 전제, 미정 값)을 적는다. GPT가 그 지점을 집중해서 본다.
   / 경고에 남은 이름이 뜨면 `--mask-file`로 추가해 다시 만든다.
2. **1회차 반박**: `python3 $S review --pack $D/pack.md --round 1 --out $D/round1_gpt.json --model <모델>`
3. **클로드 분류**: round1_gpt.json의 반박마다 `$D/round1_triage.json`에 기록한다.
   ```json
   [{"id": "R1-1", "decision": "수용|기각|확인 필요|이미 반영|사용자 결정",
     "reason": "근거(파일, 확정 사실, 근거 태그)", "change": "고친 쪽과 문안 요지",
     "issue": "사용자 결정일 때 쟁점 한 줄", "claude_view": "사용자 결정일 때 클로드 권고"}]
   ```
   / **수용**: 근거가 있고 결론을 더 정확하게 만든다 → 원본 생성 스크립트나 문서를 고친다.
   / **기각**: CLAUDE.md 확정 사실, 저장소 근거와 어긋나거나, GPT가 근거 없이 숫자·사례를 들였다. 이유를 적는다.
   / **확인 필요**: 맞을 수 있지만 데이터가 없다. 확인처를 적는다.
   / **사용자 결정**: 판단이 갈리고 어느 쪽도 근거로 정리되지 않는다. 사용자의 업계 판단이 필요하다.
   / GPT가 낸 숫자, 사례, 통계는 출처를 확인하기 전까지 [추론]. 그대로 문서에 넣지 않는다.
4. **수정 반영**: 원본을 고치고 `writing-craft` 린터를 돌린다. 수정본으로 `pack`을 다시 만든다.
5. **다음 회차**: `python3 $S review --pack $D/pack.md --round 2 --triage $D/round1_triage.json --out $D/round2_gpt.json`
   / 3, 4단계를 반복한다.
6. **종료 조건**: (a) 새 높음 반박 0건이고 재반박 0건, 또는 (b) 회차 상한(기본 3). 상한에 걸려도 남은 재반박은 사용자 결정으로 넘긴다.
7. **기록**: `python3 $S log --dir $D --out $D/../<원본 이름>_교차검토.md`
8. 보고서·PPT는 마지막에 `amoje-copywriter`로 개연성 점검(CLAUDE.md 규칙).

## 사용자 보고

/ 회차 수, 반박 건수(높음), 수용·기각·확인 필요·사용자 결정 건수, 쓴 토큰.
/ 바꾼 것 상위 3개, 기각한 것 중 사용자가 알아야 할 것, **사용자 결정표**.
/ 가림 여부와 쓴 모델을 밝힌다.

## 주의

/ GPT 응답, 패키지는 외부 모델로 나간 내용이다. 가림을 껐다면 그 사실을 보고에 적는다.
/ API 오류(401, 429)는 한 번 다시 시도하고, 계속되면 멈추고 알린다. 키나 네트워크 설정을 임의로 바꾸지 않는다.
