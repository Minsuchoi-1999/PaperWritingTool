---
name: paper-to-poster
description: 논문(PDF/DOCX)을 연구실 A0 포스터 양식의 pptx로 만든다. 논문을 읽어 포스터 JSON을 쓰고, 검사·생성·미리보기를 반복하며 분량을 포스터에 꽉 맞춘다. "포스터 만들어줘", "이 논문 포스터로", "영문 포스터", "/paper-to-poster" 같은 요청에 사용.
---

# 논문 → 연구실 포스터 (pptx)

이 폴더(`internal-tool`)의 도구로 논문을 연구실 양식 A0 포스터로 만든다. 사람이 마지막에 PowerPoint에서 다듬을 수 있는 **초안**을 만드는 것이 목표다.

## 0. 시작 전에 확인할 것 (사용자에게 물어보기)
아래 중 모르는 것만 한 번에 묻는다.
1. **논문 파일 경로** (PDF 또는 DOCX)
2. **언어**: `ko`(국내 학회, 국문 큰 제목 + 영문 작은 제목) / `en`(해외 학회, 한글 0자)
3. **출력 이름** (기본: 논문 파일명 기반, 예: `mypaper` → `examples/mypaper.poster.json`, `output/mypaper.pptx`)
4. **발표자**, 공동 제1저자 (논문에 표시가 없으면)
5. **그림 파일**: 포스터에 넣을 그림이 따로 있으면 경로. 없으면 DOCX는 내장 그림을 꺼내 쓰고, PDF는 `TODO:원문 Fig. n`으로 자리만 둔다.

## 1. 환경 준비 (처음 한 번)
```bash
python -m pip install -r requirements.txt
```
- `fonts/`에 NanumGothic-Regular/Bold.ttf, Pretendard-Regular/Bold.otf가 있어야 한다. 없으면 README의 "글꼴 준비"를 따라 공식 배포처에서 받는다(다운로드 전 사용자에게 확인).

## 2. 논문 읽기
- PDF: Read 도구로 읽는다 (길면 pages 지정).
- DOCX: 본문과 표를 텍스트로 뽑는다.
  ```bash
  python -c "import zipfile,re,sys; x=zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode('utf-8'); print('\n'.join(''.join(re.findall(r'<w:t[^>]*>([^<]*)</w:t>',p)) for p in re.findall(r'<w:p\b.*?</w:p>',x,re.S)))" 논문.docx
  ```
  내장 그림은 `word/media/`에서 꺼내 `examples/<이름>_assets/`에 저장해 쓴다.
- 영문+국문이 함께 있는 논문이면 포스터 언어에 맞는 쪽을 원문으로 쓴다.

## 3. 포스터 JSON 작성
`prompts/paper_to_poster_json.md`의 **변환 규칙 0–7절을 그대로 따른다.** 핵심만 요약하면:
- 원문에 없는 내용·숫자는 만들지 않는다. 숫자·비교·인용 번호는 지우지 않는다.
- 위계는 대제(최대 3 + 결론) / 중제(대제당 최대 3) **2단계**. 3단계 이하는 `paragraph.lead`(굵은 머리말)로 강등.
- 결론은 FINDING 2–3개 + FUTURE WORK. 참고문헌은 포스터 본문 인용분만 최대 6개, 번호 다시 매김.
- **줄글로 쓴다.** 명사형·기호 요약(`GPU 5.87× faster`) 대신 완결된 문장으로 쓰고, 결과에는 원문의 해석을 함께 싣는다.
- `en`이면 한글 0자, `title.ko` 생략, `heading.sub`는 빈 문자열.
- 스키마: `schema/poster.schema.json`. 예시: `examples/icct2026_npu_gpu.poster.json`(ko), `examples/icct2026_npu_gpu_en.poster.json`(en).

## 4. 검사 → 생성 → 맞추기 반복 (최대 6회)
```bash
python tools/validate.py examples/<이름>.poster.json      # 스키마·분량 예산·확인필요 항목
python tools/build_pptx.py examples/<이름>.poster.json    # output/<이름>.pptx + 배치 보고
```
`build_pptx.py` 마지막 줄을 보고 JSON을 고친 뒤 다시 돌린다 (규칙 8절):
| 메시지 | 할 일 |
|---|---|
| `[넘침] … N cm 초과` | 문단·표 행·카드 항목을 줄인다. 숫자는 남긴다. 한 줄 단위로 효과가 나므로 문장 길이보다 **줄 수**를 줄인다 |
| `[여유] … 단이 N cm 비어요` | 원문에서 문단·표 행·한계 카드 등을 되살린다 (지어내지 않는다) |
| `[배치] … 블록이 커서 못 넘어가요` | 단 경계 근처의 작은 문단·카드를 큰 표·그림 앞으로 옮긴다 |
| `[경고] 헤더가 본문 시작선을 넘음` | 제목을 줄이거나 저자 표기를 줄인다 |

목표: 넘침 0, 두 단 여유 각각 0–1.5 cm. 결론 요약을 줄이면 결론 박스가 낮아져 오른쪽 단 공간이 늘어난다.

## 5. 눈으로 확인
```bash
python tools/preview.py output/<이름>.pptx                # output/<이름>.png, 넘친 텍스트 목록
```
- PNG를 Read 도구로 열어 직접 본다: 겹침, 빈 공간, 표 열 너비, 그림 비율, 한글 섞임(en).
- `넘친 텍스트: 0개`가 아니면 4단계로 돌아간다.
- 미리보기는 근사치다. 최종 확인은 사용자가 PowerPoint에서 한다 (글꼴 4개 설치 필요).

## 6. 사용자에게 보고
짧게 정리한다.
- 결과 파일 경로: `output/<이름>.pptx`, 미리보기 `output/<이름>.png`
- 남는 공간(왼쪽/오른쪽 단), 넘침 0 여부, 반복 횟수
- 원문에서 생략한 내용 (`source_trace` 기준)
- 사용자가 확인할 것: `(확인 필요)` 항목, `TODO` 그림, 국문 이름·발표자 표기
