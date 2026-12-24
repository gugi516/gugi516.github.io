# CV (이력서)

> 이 문서는 `public/cv/` 폴더 설명서다. public/ 아래 파일은 전부 URL 로 공개되므로
> 문서(README)는 여기 docs/public_assets/ 에 둔다 (2026-10-21 이동).

Contact 섹션의 "CV (PDF)" 다운로드 버튼이 가리키는 파일을 여기에 둡니다.

> **CV 정본(2026-12-24~)은 이 repo 가 아니라
> `D:\my_research\02.projects\04.cv_website\files\Jang_Gukhwa_CV_261224.docx` 입니다.**
> 사용자가 그 docx 를 Word 로 직접 수정합니다. 이 폴더의 `Jang_Gukhwa_CV.pdf` 는
> 그 docx 를 LibreOffice 로 변환한 결과이고, 사이트 버튼 3곳(히어로·Contact 카드·사이드바)이
> 이 PDF 를 그대로 서빙합니다 (site.json `contact.cvFullUrl` = `/cv/Jang_Gukhwa_CV.pdf`).
> 같은 날 잠깐 썼던 구글 문서 export 링크는 폐기했습니다. `cv/build_cv.py` 파이프라인이 만드는
> `cv/Jang_Gukhwa_CV_v1.docx` 도 더 이상 방문자 CV 와 무관합니다.

## 갱신 절차

정본 docx 를 고친 뒤, repo 루트에서 PowerShell 로:

```powershell
& "C:\Program Files\LibreOffice\program\soffice.exe" --headless --convert-to pdf --outdir $env:TEMP "D:\my_research\02.projects\04.cv_website\files\Jang_Gukhwa_CV_261224.docx"
Copy-Item "$env:TEMP\Jang_Gukhwa_CV_261224.pdf" public\cv\Jang_Gukhwa_CV.pdf -Force
git add public/cv/Jang_Gukhwa_CV.pdf
git commit -m "update: public/cv CV PDF 갱신"
git push
```

- **Word 내보내기·docx2pdf·Word COM 금지.** Cambria 서브셋 일부가 임베드되지 않아 자간이 깨집니다.
  반드시 LibreOffice headless 로 변환합니다.
- 파일명은 **`Jang_Gukhwa_CV.pdf`** 로 고정합니다 (URL 안정성). 정본 docx 이름이 바뀌어도
  이 PDF 이름은 그대로 두세요. 바꾸려면 site.json 의 `cvFullUrl` 도 같이 바꿔야 합니다.

## 동작

- PDF가 있으면 → Contact 카드 + 사이드바에 "CV (PDF)" 다운로드 버튼이 표시됩니다.
- `cvUrl` 이 빈 문자열이거나 파일이 없으면 → 버튼 자동 숨김 (단, 경로만 있고 파일이
  없으면 클릭 시 404 가 되므로, PDF를 올린 뒤 push 하세요).

## CV 갱신

새 버전이 나오면 같은 파일명으로 덮어쓰고 push 하면 됩니다 (링크 그대로 유지).
버전 관리가 필요하면 `_archive/` 하위에 날짜별로 보관하세요 (사이트 미노출).
