# CV (이력서)

> 이 문서는 `public/cv/` 폴더 설명서다. public/ 아래 파일은 전부 URL 로 공개되므로
> 문서(README)는 여기 docs/public_assets/ 에 둔다 (2026-10-21 이동).

Contact 섹션의 "CV (PDF)" 다운로드 버튼이 가리키던 파일을 여기에 둡니다.

> **2026-12-24 부터 CV 버튼(히어로·Contact·사이드바)은 이 폴더의 PDF 가 아니라
> 구글 문서의 PDF 내보내기 링크를 가리킵니다** (site.json `contact.cvFullUrl`,
> 문서 수정 즉시 방문자 PDF 에 반영). 이 폴더의 `Jang_Gukhwa_CV.pdf` 는 사이트에서
> 참조되지 않는 로컬 백업입니다. 아래 사용법은 로컬 PDF 서빙으로 되돌릴 때만 유효합니다.

## 사용법 (구버전 - 로컬 PDF 서빙 시)

1. CV PDF 는 `cv/make_pdf.ps1 -Publish` 가 생성·복사합니다 (LibreOffice 변환).
   `powershell -NoProfile -ExecutionPolicy Bypass -File cv\make_pdf.ps1 -Publish`
2. 파일명은 **`Jang_Gukhwa_CV.pdf`** 로 이 폴더(`public/cv/`)에 들어갑니다.
   - site.json `contact.cvFullUrl` 이 `/cv/Jang_Gukhwa_CV.pdf` 를 가리킵니다.
   - 다른 파일명을 쓰려면 site.json 의 `cvFullUrl` 도 같이 바꾸세요.
3. `git add . && git commit -m "add: CV PDF" && git push`

## 동작

- PDF가 있으면 → Contact 카드 + 사이드바에 "CV (PDF)" 다운로드 버튼이 표시됩니다.
- `cvUrl` 이 빈 문자열이거나 파일이 없으면 → 버튼 자동 숨김 (단, 경로만 있고 파일이
  없으면 클릭 시 404 가 되므로, PDF를 올린 뒤 push 하세요).

## CV 갱신

새 버전이 나오면 같은 파일명으로 덮어쓰고 push 하면 됩니다 (링크 그대로 유지).
버전 관리가 필요하면 `_archive/` 하위에 날짜별로 보관하세요 (사이트 미노출).
