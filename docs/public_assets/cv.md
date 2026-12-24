# CV (이력서)

> 이 문서는 `public/cv/` 폴더 설명서다. public/ 아래 파일은 전부 URL 로 공개되므로
> 문서(README)는 여기 docs/public_assets/ 에 둔다 (2026-10-21 이동).

CV 다운로드 버튼이 가리키는 파일을 여기에 둡니다. **2026-12-24 부터 2종(영문·국문)입니다.**

| 서빙 경로 | 내용 | site.json 필드 |
|---|---|---|
| `/cv/Jang_Gukhwa_CV.pdf` | 영문 CV | `contact.cvFullUrl` |
| `/cv/Jang_Gukhwa_CV_KR.pdf` | 국문 CV | `contact.cvKoUrl` |

> **CV 정본(2026-12-24~)은 이 repo 가 아니라 my_research 쪽 docx 2개입니다.**
> - 영문판 `D:\my_research\02.projects\04.cv_website\files\Jang_Gukhwa_CV_English.docx`
> - 국문판 `D:\my_research\02.projects\04.cv_website\files\Jang_Gukhwa_CV_Korean.docx`
>
> 사용자가 두 docx 를 Word 로 직접 수정합니다. 이 폴더의 PDF 2개는 그 docx 를 LibreOffice 로
> 변환한 결과입니다. 같은 날 잠깐 썼던 구글 문서 export 링크는 폐기했습니다.
> `cv/build_cv.py` 파이프라인이 만드는 `cv/Jang_Gukhwa_CV_v1.docx` 도 방문자 CV 와 무관합니다.

## 갱신 절차

정본 docx 를 고친 뒤 (바뀐 쪽만, 또는 둘 다), repo 루트에서 PowerShell 로:

```powershell
$src = "D:\my_research\02.projects\04.cv_website\files"
$so  = "C:\Program Files\LibreOffice\program\soffice.exe"
# soffice 에 두 파일을 한 번에 넘기면 한쪽만 변환되는 일이 있다 - 파일마다 따로 호출한다.
& $so --headless --convert-to pdf --outdir $env:TEMP "$src\Jang_Gukhwa_CV_English.docx"
& $so --headless --convert-to pdf --outdir $env:TEMP "$src\Jang_Gukhwa_CV_Korean.docx"
Copy-Item "$env:TEMP\Jang_Gukhwa_CV_English.pdf" public\cv\Jang_Gukhwa_CV.pdf    -Force
Copy-Item "$env:TEMP\Jang_Gukhwa_CV_Korean.pdf"  public\cv\Jang_Gukhwa_CV_KR.pdf -Force
git add public/cv/Jang_Gukhwa_CV.pdf public/cv/Jang_Gukhwa_CV_KR.pdf
git commit -m "update: public/cv CV PDF 갱신"
git push
```

- **Word 내보내기·docx2pdf·Word COM 금지.** Cambria 서브셋 일부가 임베드되지 않아 자간이 깨집니다.
  반드시 LibreOffice headless 로 변환합니다.
- 파일명은 **`Jang_Gukhwa_CV.pdf`(영문)·`Jang_Gukhwa_CV_KR.pdf`(국문)** 로 고정합니다 (URL 안정성).
  정본 docx 이름이 바뀌어도 이 PDF 이름은 그대로 두세요. 바꾸려면 site.json 의
  `cvFullUrl`·`cvKoUrl` 도 같이 바꿔야 합니다.

## 동작

- 버튼은 3곳(히어로·Contact 카드·사이드바)이고, **라우트 언어로 분기합니다.**
  - 국문 페이지 `/` → 국문 CV + 영문 CV 2버튼 (라벨 `CV 다운로드 (국문)` / `CV 다운로드 (영문)`)
  - 영문 페이지 `/en` → 영문 CV 1버튼 (`Download CV`)
- 분기는 CSS(`data-only`)가 아니라 `lang` prop 의 서버 렌더 조건문입니다 - 영문 페이지 DOM 에
  국문 CV 링크가 아예 들어가지 않습니다 (`Home.astro`, `SideBarFooter.astro`).
- `cvFullUrl`·`cvKoUrl` 이 빈 문자열이면 해당 버튼은 숨겨집니다. 경로만 있고 파일이
  없으면 클릭 시 404 가 되므로, PDF를 올린 뒤 push 하세요.

## CV 갱신

새 버전이 나오면 같은 파일명으로 덮어쓰고 push 하면 됩니다 (링크 그대로 유지).
버전 관리가 필요하면 `_archive/` 하위에 날짜별로 보관하세요 (사이트 미노출).
