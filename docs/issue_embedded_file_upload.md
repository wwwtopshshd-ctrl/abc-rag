# 이슈: 대시보드 챗봇에 임베딩 파일 업로드 기능 추가

- 상태: 구현 완료 (커밋 대기)
- 작성일: 2026-07-17
- 담당: opencode

## 요약

배포된 Streamlit 대시보드의 챗봇 페이지에서 사용자가 자신의 파일(CSV / Excel / TXT / Markdown)을
업로드할 수 있도록 개선한다. 업로드된 파일 내용은 대화 컨텍스트에 임베딩되어 Groq LLM이
질문에 답할 때 우선 참고한다. 이로써 고정된 Yes24 베스트셀러 데이터셋 외에도 사용자 문서 기반
질의응답이 가능해진다.

## 배경

- 현재 챗봇(`src/components/chatbot.py`)은 `data/yes24_it_mobile_bestseller.csv` 하나만 컨텍스트로 사용.
- 사용자가 자체 자료(예: 내부 도서 목록, 강의 자료, 메모)를 바탕으로 질문하려면 할 수 없음.
- 배포 환경에서는 로컬 파일에 접근할 수 없으므로, 웹 UI를 통한 업로드가 필요.

## 목표

1. 챗봇 페이지에 파일 업로드 위젯 추가.
2. 지원 형식: `.csv`, `.xlsx`, `.xls`, `.txt`, `.md`
3. 표 형식 파일은 DataFrame으로 파싱하여 미리보기와 함께 컨텍스트에 포함.
4. 텍스트/마크다운 파일은 본문을 컨텍스트에 포함.
5. 업로드 내용은 도서 목록 컨텍스트와 함께 LLM에 전달되며, 관련 시 우선 참고.

## 구현 계획

### 1. `src/data_loader.py`
- `load_uploaded_file(uploaded_file)` 신규 함수 추가.
  - `io.BytesIO`로 업로드 바이트를 읽음.
  - CSV: `pd.read_csv(encoding="utf-8-sig")`
  - Excel: `pd.read_excel` (openpyxl 필요)
  - TXT/MD: 텍스트 디코딩(utf-8-sig → cp949 폴백)
  - 반환: `(DataFrame | None, text)` 튜플
- `import io` 추가.

### 2. `src/components/chatbot.py`
- `SYSTEM_PROMPT`에 "업로드 문서 우선 참고" 규칙 추가.
- `_build_uploaded_context(df, text)` : 업로드 내용을 최대 6000자 컨텍스트 문자열로 변환.
- `chat_with_groq(..., uploaded_context="")` : 도서 컨텍스트 뒤에 업로드 문서 섹션을 추가.
- `page_chatbot` :
  - `st.file_uploader` 위젯 추가 (type 제한).
  - 업로드 시 파싱 + 성공 메시지 + 미리보기(expander).
  - 업로드 실패 시 에러 표시.
  - 채팅 호출 시 `uploaded_context` 전달.

### 3. `src/app.py`
- `page_chatbot(df)` 시그니처 변경 없음 → 추가 수정 불필요.

### 4. `requirements.txt`
- `openpyxl>=3.1.0` 추가 (Excel 읽기 의존성).

## 검증

- `streamlit run src/app.py` 실행 후 챗봇 페이지에서 CSV/Excel/TXT/MD 업로드 동작 확인.
- API Key 입력 후 "업로드한 파일 내용 기반으로 ~ 설명해줘" 질문 시 업로드 내용이 반영되는지 확인.
- 지원하지 않는 확장자는 `file_uploader`에서 차단됨을 확인.

## 비고

- GitHub CLI/토큰이 없어 이슈는 로컬(`docs/issue_embedded_file_upload.md`)에 기록함.
- 실제 GitHub 이슈 생성은 인증 토큰 확보 후 `gh issue create` 또는 API로 이관 가능.
