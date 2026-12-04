---
name: fix-build
description: LaTeX 컴파일 오류나 경고(Undefined reference, Missing $, Overfull hbox 등)를 찾아 고친다. "컴파일 안 돼", "빌드 오류", "PDF가 안 나와" 같은 요청에 사용.
---

# 컴파일 오류 고치기

1. 이 폴더에서 `latexmk`를 실행한다.
2. `build/main.log`에서 첫 번째 오류(`!` 줄 또는 `file:line:` 형식)를 찾는다. 오류는 앞에서부터 하나씩 고친다. 뒤쪽 오류는 앞 오류 때문인 경우가 많다.
3. 원인을 한국어로 한 줄 설명하고, 해당 위치를 최소한으로 고친다.
4. 다시 컴파일해서 오류가 없어질 때까지 반복한다.
5. 끝나면 남은 경고를 정리해 보여 준다:
   - Undefined reference / citation: 오타인지, bib에 없는지 확인
   - Overfull hbox: 심한 것(10pt 이상)만 알려 준다
6. 패키지가 없다는 오류(`File 'xxx.sty' not found`)는 직접 설치하지 말고, 설치 방법(TeX Live: `tlmgr install 패키지명`)을 사용자에게 안내한다.

본문 내용(문장, 수치)은 오류 수정에 꼭 필요할 때만 건드린다.
