# 연구실 논문 작성 환경: VS Code + LaTeX + Claude Code

Prism 대신 쓰는 연구실 표준 환경입니다. 각자 자기 PC에서, 각자 Claude 계정으로 씁니다.

| Prism에서 하던 것 | 여기서는 |
|---|---|
| LaTeX 편집 + PDF 미리보기 | VS Code + LaTeX Workshop (저장하면 자동 컴파일, 옆 탭에 PDF) |
| 편집기 안 AI 채팅 | VS Code의 Claude Code 패널 (파일을 직접 읽고 고침) |
| 문장 다듬기 | `/polish` |
| 컴파일 오류 해결 | `/fix-build` |
| 인용 찾기, bib 정리 | `/cite` (실제 존재를 검색으로 확인한 논문만 넣음) |
| 리뷰어 대응 | `/rebuttal` |
| 공동 작업 | GitHub 저장소 (+ 실시간 동시 편집이 필요하면 VS Code Live Share) |
| 학회 포스터 | `/paper-to-poster` (논문 → 연구실 A0 포스터 pptx, [8번](#8-포스터-만들기)) |

## 처음 받는 법

이 저장소(비공개)에 초대를 받았다면, 아래 1번에서 Git을 설치한 뒤 원하는 위치(예: 문서 폴더)에서:

```powershell
git clone https://github.com/Minsuchoi-1999/PaperWritingTool.git
```

Git이 아직 없으면 GitHub 페이지의 **Code → Download ZIP**으로 받아도 됩니다.
키트가 업데이트되면 받은 폴더에서 `git pull`로 최신본을 받습니다.

---

## 1. 기본 프로그램 설치 (Windows)

PowerShell을 열고 하나씩 실행합니다.

```powershell
winget install Microsoft.VisualStudioCode
```

```powershell
winget install Git.Git
```

```powershell
irm https://claude.ai/install.ps1 | iex
```

마지막 줄은 Claude Code 설치입니다. 설치 후 터미널에서 `claude`를 한 번 실행해 자기 Claude 계정으로 로그인합니다.

- 설치 메시지에 `...\.local\bin is not in your PATH`가 나오고 `claude: command not found`가 뜨면, 아래 명령을 실행한 뒤 **터미널과 VS Code를 모두 껐다 켭니다**.

  ```powershell
  [Environment]::SetEnvironmentVariable('Path', [Environment]::GetEnvironmentVariable('Path','User') + ";$env:USERPROFILE\.local\bin", 'User')
  ```
- `Failed to download`나 `ENOTFOUND` 오류는 대개 일시적인 네트워크 문제입니다. 잠시 후 다시 실행하세요.

**Mac**은 Homebrew로 `brew install --cask visual-studio-code`, `brew install git`, 그리고 `curl -fsSL https://claude.ai/install.sh | bash`.

## 2. TeX Live 설치

- **Windows**: https://tug.org/texlive/windows.html 에서 `install-tl-windows.exe`를 받아 실행합니다. 기본(full) 설치를 권장합니다. 용량이 크고(약 8GB) 30분~1시간 이상 걸립니다. latexmk, XeLaTeX, 한글(kotex)이 모두 들어 있습니다.
- **Mac**: `brew install --cask mactex-no-gui`

용량을 줄이려고 설치 화면에서 small 구성을 골랐다면, 설치 후 새 터미널에서 템플릿에 필요한 패키지를 추가합니다:

```powershell
tlmgr install latexmk cleveref collection-langkorean
```

MiKTeX도 되지만, latexmk를 쓰려면 Perl을 따로 설치해야 해서 TeX Live를 권장합니다.

## 3. VS Code 확장 설치

```powershell
code --install-extension james-yu.latex-workshop
```

```powershell
code --install-extension anthropic.claude-code
```

## 4. 설치 점검

이 폴더에서:

```powershell
.\check-setup.ps1
```

실행이 막히면(스크립트 실행 정책) 이 한 줄로 실행합니다:

```powershell
powershell -ExecutionPolicy Bypass -File .\check-setup.ps1
```

## 5. 새 논문 시작

1. `template` 폴더를 통째로 **이 키트 폴더 바깥**(예: `문서\papers\`)에 복사하고 이름을 바꿉니다(예: `2026-icct-paper`). 키트 폴더 안에서 논문을 쓰면 `git pull` 할 때 섞이니, 키트 폴더는 원본으로만 둡니다.
2. VS Code에서 **파일 → 폴더 열기**로 그 폴더를 엽니다. 확장 설치를 권하는 알림이 뜨면 설치합니다.
3. `main.tex`를 열고 저장(Ctrl+S)하면 컴파일되고, 오른쪽 위 PDF 아이콘으로 미리보기가 열립니다.
4. 학회 템플릿(.cls/.sty)을 쓰려면 그 파일들을 이 폴더에 넣고 `main.tex`의 `\documentclass`를 바꿉니다. 바꾸는 작업도 Claude에게 시키면 됩니다: "이 폴더에 넣은 IEEE 템플릿으로 main.tex 바꿔줘".

**한글 논문**: `main.tex`의 Korean 안내대로 `\usepackage{kotex}`를 켜고, `latexmkrc`에서 `$pdf_mode = 5;`로 바꿉니다.

## 6. Claude 쓰는 법

VS Code 왼쪽(또는 오른쪽)의 Claude 아이콘을 눌러 패널을 엽니다. 한국어로 말하면 됩니다.

- "introduction 두 번째 문단 다듬어줘" 또는 `/polish sections/introduction.tex`
- "컴파일 오류 고쳐줘" 또는 `/fix-build`
- "method 섹션 세 번째 문장에 인용 필요해. 후보 찾아줘" 또는 `/cite`
- "리뷰 붙여 넣을게, rebuttal 초안 써줘" 또는 `/rebuttal`
- "표 1을 booktabs 스타일로 바꾸고 소수점 둘째 자리로 맞춰줘"
- "이 그림(figures/a.png) 캡션 써줘"

Claude는 폴더의 `CLAUDE.md` 규칙을 따릅니다. 주장·수치를 바꾸지 않고, 확인되지 않은 인용은 넣지 않으며, 커밋은 요청할 때만 합니다. 연구실 규칙을 바꾸고 싶으면 이 파일을 고치면 됩니다.

**주의**: Claude가 고친 내용은 꼭 직접 읽어 보세요. 특히 인용은 링크를 열어 확인하는 습관을 들이세요.

## 7. 공동 작업 (GitHub)

1. 한 명이 GitHub에 비공개(private) 저장소를 만들고 공저자를 초대합니다.
2. 각자 clone해서 작업하고, 작업 단위로 commit/push 합니다. Claude에게 "변경사항 요약해서 커밋하고 푸시해줘"라고 해도 됩니다.
3. 같은 섹션을 동시에 고치면 충돌이 날 수 있으니 섹션별로 담당을 나누는 게 편합니다. 충돌이 나면 "충돌 해결해줘"라고 하면 됩니다.
4. 미팅 중 실시간으로 같이 고치려면 VS Code의 **Live Share** 확장을 씁니다.

## 8. 포스터 만들기

논문(PDF/DOCX)을 넣으면 연구실 양식 A0 포스터(pptx) 초안을 만듭니다. Claude가 논문을 읽고 포스터에 맞게 요약하고, 도구가 연구실 양식으로 배치합니다. 마지막 손질은 PowerPoint에서 합니다.

**처음 한 번만 준비**

1. Python 설치 (이미 있으면 건너뜀)

   ```powershell
   winget install Python.Python.3.12
   ```

2. 필요한 패키지 설치 (`paper-to-poster` 폴더에서)

   ```powershell
   cd paper-to-poster
   python -m pip install -r requirements.txt
   ```

3. 글꼴 설치: `paper-to-poster/fonts/`의 **네 파일**(NanumGothic Regular·Bold, Pretendard Regular·Bold)을 각각 더블클릭하고 "설치". 설치하지 않으면 PowerPoint에서 줄바꿈이 달라집니다.

**쓰는 법**

1. VS Code에서 **`paper-to-poster` 폴더를 엽니다** (File → Open Folder). 저장소 최상위를 열면 `/paper-to-poster`가 보이지 않습니다.
2. Claude 패널에서:
   - "/paper-to-poster 이 논문으로 국문 포스터 만들어줘: C:\경로\내논문.pdf"
   - "/paper-to-poster 영문 포스터로, 발표자는 홍길동" (해외 학회용: 한글 0자, 본문 Pretendard)
3. Claude가 논문 읽기 → 포스터 내용 작성 → 검사 → pptx 생성 → 분량 맞추기 → 미리보기 확인을 알아서 반복합니다. 결과는 `paper-to-poster/output/`에 pptx와 미리보기 PNG로 나옵니다.
4. 마음에 안 드는 부분은 말로 고칩니다: "3.2 결과 해석을 더 넣어줘", "제목 좀 줄여줘", "요약식 말고 줄글로".

**주의**: 포스터 숫자는 꼭 원문과 대조하세요. Claude는 원문에 없는 내용을 넣지 않도록 되어 있고, 각 문단을 원문 어디서 가져왔는지와 무엇을 뺐는지는 `examples/<이름>.poster.json`의 `source_trace`에 남습니다. 자세한 구조는 [`paper-to-poster/README.md`](paper-to-poster/README.md).

## 폴더 구성

```
PaperWritingTool/
├── README.md            이 문서
├── check-setup.ps1      설치 점검 스크립트 (Windows)
├── template/            새 논문마다 복사해서 쓰는 틀
│   ├── main.tex
│   ├── sections/        섹션별 본문
│   ├── figures/
│   ├── refs.bib
│   ├── latexmkrc        컴파일 설정
│   ├── CLAUDE.md        Claude가 따르는 연구실 규칙
│   ├── .claude/         Claude 권한 설정, 스킬(/polish, /fix-build, /cite, /rebuttal)
│   └── .vscode/         VS Code 설정, 추천 확장
└── paper-to-poster/     논문 → 연구실 A0 포스터(pptx) 도구 (8번)
    ├── .claude/         스킬(/paper-to-poster)
    ├── prompts/         포스터 변환 규칙
    ├── tools/           검사·생성·미리보기 스크립트
    ├── fonts/           나눔고딕·Pretendard (OFL)
    ├── templates/       연구실 포스터 양식
    ├── examples/        예시 (ICCT 2026)
    └── output/          생성 결과 (git 제외)
```
