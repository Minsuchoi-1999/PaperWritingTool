# paper-to-poster: 논문 → 연구실 포스터(pptx)

## 가장 쉬운 사용법 (팀원용)
1. 저장소를 받는다 (`git clone` 또는 `git pull`)
2. Claude Code에서 **`paper-to-poster` 폴더를 열고** 이렇게 말한다 (저장소 최상위가 아니라 이 폴더를 열어야 스킬이 보인다):
   > `/paper-to-poster` 이 논문으로 영문 포스터 만들어줘: ../내논문.pdf
3. Claude가 논문 읽기 → JSON 작성 → 검사 → pptx 생성 → 분량 맞추기 → 미리보기 확인까지 알아서 반복하고, `output/`에 pptx와 미리보기 PNG를 남긴다
4. PowerPoint에서 열어 마무리 (글꼴 4개 설치 필요, 아래 "글꼴 준비")

- 스킬 정의: `.claude/skills/paper-to-poster/SKILL.md` (Claude가 따르는 작업 순서)
- 언어: `ko` = 국문 큰 제목 + 영문 작은 제목, 본문 나눔고딕 / `en` = 해외 학회용, 한글 0자, 본문 Pretendard
- 공유할 때 함께 보내야 하는 것: 폴더 전체 (`fonts/`, `templates/` 포함). 글꼴은 OFL 라이선스라 재배포 가능. `output/`과 개인 논문 JSON은 빼도 된다

## 구조 (v0.1)
```
논문(PDF/DOCX)
   │  각자 로컬 Claude Code + 공유 프롬프트 (prompts/paper_to_poster_json.md)
   ▼
포스터 JSON  ── tools/validate.py 로 스키마·분량 검사 ── 사람이 JSON 검토·수정
   │
   ▼
tools/build_pptx.py  →  연구실 양식 A0 포스터 .pptx  →  PowerPoint에서 마무리
```
- 툴에는 LLM이 없어요. 논문 해석·요약·번역은 각자 Claude Code가 하고, 툴은 **JSON → 우리 양식 pptx**만 책임져요.

## 폴더
| 경로 | 내용 |
|---|---|
| `poster_template_spec.md` | 원본 포스터에서 추출한 양식 명세 (크기, 그리드, 글꼴, 색, 컴포넌트) |
| `DESIGN.md` | 전체 설계와 결정 기록 |
| `schema/poster.schema.json` | 포스터 JSON 규격 (팀 공통 계약) |
| `prompts/paper_to_poster_json.md` | Claude Code에 붙여넣는 공유 프롬프트와 변환 규칙 |
| `tools/validate.py` | 스키마 + 칸별 분량 예산 + `확인 필요` 항목 검사 |
| `tools/build_pptx.py` | JSON → 연구실 양식 A0 pptx, 두 단 배치·분량 보고 |
| `tools/preview.py` | pptx → PNG 미리보기, 넘친 텍스트 검사 |
| `templates/lab_a0_poster.pptx` | 연구실 포스터 원본 양식 (로고만 사용) |
| `examples/` | 예시 JSON: ICCT 2026 NPU·GPU 논문 (`icct2026_final` = 최종본 영문, `_npu_gpu` = 국문, `_npu_gpu_en` = 영문 초안) |
| `output/` | 생성 결과 (git에 올라가지 않음) |

## 글꼴 준비
- `fonts/`에 나눔고딕(Regular·Bold)과 Pretendard(Regular·Bold)가 들어 있어요. 둘 다 OFL 라이선스예요(`*-OFL.txt`).
  - 출처: 나눔고딕 = Google Fonts 공식 저장소, Pretendard v1.3.9 = orioncactus/pretendard 공식 저장소
- 생성기와 미리보기는 이 파일로 글자 폭을 재요. 따로 설치하지 않아도 돼요.
- **PowerPoint에서 열어 볼 PC에는 네 파일을 설치해야** 같은 모양으로 보여요. 파일을 더블클릭하고 "설치"를 누르면 돼요. 설치하지 않으면 PowerPoint가 다른 글꼴로 바꿔 보여줘서 줄바꿈이 달라질 수 있어요.

## 사용법
1. `pip install jsonschema python-pptx pillow`
2. Claude Code에서 이 폴더를 열고 `prompts/paper_to_poster_json.md`의 프롬프트 본문을 붙여넣기
3. `python tools/validate.py examples/내논문.poster.json` → 오류·초과 0개가 될 때까지
4. `python tools/build_pptx.py examples/내논문.poster.json` → `output/내논문.pptx`
   - 마지막 줄의 `[넘침]` / `[여유]` 메시지를 보고 JSON 분량을 조절 (프롬프트 8절)
5. `python tools/preview.py output/내논문.pptx` → `output/내논문.png` 미리보기, 넘친 텍스트 목록 출력
