# 설치 점검 (Windows). PowerShell에서 실행:  .\check-setup.ps1
# 설치나 설정 변경은 하지 않고, 필요한 프로그램이 있는지만 확인합니다.

$items = @(
    @{ cmd = 'code';     name = 'VS Code';              how = 'winget install Microsoft.VisualStudioCode' },
    @{ cmd = 'git';      name = 'Git';                  how = 'winget install Git.Git' },
    @{ cmd = 'latexmk';  name = 'latexmk (TeX Live)';   how = 'README의 "2. TeX Live 설치" 참고' },
    @{ cmd = 'pdflatex'; name = 'pdfLaTeX (TeX Live)';  how = 'README의 "2. TeX Live 설치" 참고' },
    @{ cmd = 'xelatex';  name = 'XeLaTeX (한글용)';      how = 'TeX Live에 포함' },
    @{ cmd = 'bibtex';   name = 'BibTeX';               how = 'TeX Live에 포함' },
    @{ cmd = 'claude';   name = 'Claude Code';          how = 'irm https://claude.ai/install.ps1 | iex' }
)

$missing = 0
foreach ($i in $items) {
    $found = Get-Command $i.cmd -ErrorAction SilentlyContinue
    if ($found) {
        Write-Host ("[OK]   {0}" -f $i.name) -ForegroundColor Green
    } else {
        $missing++
        Write-Host ("[없음] {0}  ->  {1}" -f $i.name, $i.how) -ForegroundColor Yellow
    }
}

if (Get-Command code -ErrorAction SilentlyContinue) {
    $ext = & code --list-extensions 2>$null
    foreach ($e in 'james-yu.latex-workshop', 'anthropic.claude-code') {
        if ($ext -contains $e) {
            Write-Host ("[OK]   VS Code 확장 {0}" -f $e) -ForegroundColor Green
        } else {
            $missing++
            Write-Host ("[없음] VS Code 확장 {0}  ->  code --install-extension {0}" -f $e) -ForegroundColor Yellow
        }
    }
}

Write-Host ""
if ($missing -eq 0) {
    Write-Host "모두 준비됐습니다. template 폴더를 VS Code로 열어 main.tex를 저장해 보세요." -ForegroundColor Green
} else {
    Write-Host ("{0}개 항목이 없습니다. 설치 후 터미널을 새로 열고 다시 실행하세요." -f $missing) -ForegroundColor Yellow
}
