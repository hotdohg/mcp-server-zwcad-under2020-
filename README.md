# ZWCAD MCP Server (ZWCAD 2018 / 2019)

Claude 데스크톱 앱에서 ZWCAD 도면을 조회·작성·수정할 수 있게 해 주는 MCP 서버입니다.
ZWCAD의 COM(ActiveX) API를 Python(pywin32)으로 호출하며, ZRX 플러그인이나 별도 LISP 로드는 필요 없습니다.

ZWCAD 2018, 2019 등 2020 이전 버전에서 확인했습니다. 2018에서 빈 문자열 시스템 변수 설정이 거부되고 명령줄 ssget이 실패하는 등의 제약이 있어, 이를 피해 가는 방식으로 구현했습니다.

## 설치 (일반 사용자)

[`dist/ZWCAD-MCP_v1.0.0.mcpb`](dist/ZWCAD-MCP_v1.0.0.mcpb) 파일 하나로 설치합니다. Python 실행 환경이 포함되어 있어 Python 설치나 설정 파일 수정이 필요 없습니다.

- **방법 1**: `.mcpb` 파일 더블클릭 → 앱 선택 창에서 **Claude** → **설치**
- **방법 2**: Claude 데스크톱 **설정 → 확장 프로그램** 화면에 `.mcpb` 파일을 끌어다 놓기 → **설치**

설치 후 ZWCAD에서 도면을 연 상태로 Claude에게 `ZWCAD 연결 상태 확인해줘` 라고 입력해 ZWCAD 버전과 도면 이름이 나오면 완료입니다.

> 회사 정책으로 데스크톱 확장이 꺼져 있으면 확장 프로그램 메뉴가 보이지 않습니다. 이때는 아래 개발자 설치 방법을 사용하세요.

## 사용 예

- `이 도면 요약해줘. 레이어별 객체 수랑 블록 목록`
- `도면에서 SENSOR 들어간 문자 다 찾아줘`
- `선택한 블록 속성 TAG, 품명, 모델 표로 정리해줘`
- `0,0에서 200x100 사각형 그리고 가운데 '제어반' 문자 넣어줘. 레이어 PANEL, 빨간색`
- `CABLE 레이어 문자 높이 전부 2.5로 바꿔줘`
- (PDF·사진 첨부) `이 도면 ZWCAD에 그려줘. 치수는 도면에 적힌 대로`
- `실행취소 해줘`

## 제공 도구 (40개)

| 분류 | 도구 |
|---|---|
| 문서 | get_status, new_drawing, open_drawing, activate_drawing, save_drawing, close_drawing |
| 그리기 | draw_line, draw_polyline, draw_rectangle, draw_circle, draw_arc, draw_ellipse, draw_point |
| 문자·치수 | add_text, add_mtext, add_dimension, add_radial_dimension |
| 블록·해치 | insert_block, set_block_attributes, add_hatch |
| 조회 | summarize_drawing, list_entities, get_entity, get_selected_entities, find_text |
| 수정 | modify_entity, transform_entities, offset_entity, delete_entities, undo |
| 레이어 | list_layers, set_layer |
| 화면·기타 | zoom, regen, get_variable, set_variable, send_command, run_lisp, cancel_command, export_pdf |

## 구현 메모

- **대용량 도면**: `summarize_drawing`, `list_entities`, `find_text`는 LISP 파일을 생성해 ZWCAD 안에서 한 번에 처리하고 결과를 파일로 받습니다. 4만 개 객체 도면도 수 초 안에 끝납니다.
- **LISP 실행**: 명령줄에 직접 입력하는 대신 `.lsp` 파일을 만들어 `(load ...)` 하는 방식이라 ZWCAD 2018에서도 `ssget` 등이 정상 동작합니다. 결과와 오류는 파일과 `USERS5` 변수로 돌려받습니다.
- **매개변수 전달**: `USERS1`~`USERS4` 시스템 변수를 사용하며, 빈 값은 `~`로 대신합니다 (ZWCAD 2018은 빈 문자열 설정을 거부).
- **명령 실행 중 처리**: 다른 명령이 실행 중이면(`CMDACTIVE`) 자동으로 취소한 뒤 실행합니다.
- **임시 파일**: `ZWCAD_MCP_TMP` → `%PUBLIC%\zwcad_mcp` → `C:\Temp\zwcad_mcp` 순서로 ASCII 경로를 찾아 사용하고, 처리 후 바로 삭제합니다.

## 알려진 문제

- `export_pdf`: ZWCAD 2018에서 내용이 빈 PDF가 저장됩니다. 현재는 ZWCAD의 PLOT 기능을 직접 쓰는 것을 권장합니다.

## 개발자 설치 (확장 프로그램을 쓸 수 없을 때)

Windows, Python 3.10 이상 필요.

```bat
cd C:\zwcad-mcp
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python test_connection.py
```

Claude 데스크톱 **설정 → 개발자 → 구성 편집**에서 `claude_desktop_config.json`에 아래처럼 추가하고 Claude를 재시작합니다 (`claude_desktop_config.example.json` 참고).

```json
{
  "mcpServers": {
    "zwcad": {
      "command": "C:\\zwcad-mcp\\.venv\\Scripts\\python.exe",
      "args": ["C:\\zwcad-mcp\\zwcad_mcp_server.py"]
    }
  }
}
```

환경 변수 `ZWCAD_PROGID`로 COM ProgID를 강제 지정할 수 있습니다 (기본: `ZWCAD.Application.2019` → `ZWCAD.Application` 순서로 시도).

## .mcpb 빌드

Windows용 휴대용 Python(NuGet `python` 패키지)과 의존성을 묶어 `.mcpb`를 만듭니다. Linux/macOS에서도 빌드할 수 있습니다 (Python 3, Node.js, curl, unzip 필요).

```bash
./mcpb/build_mcpb.sh          # → dist/ZWCAD-MCP_v<version>.mcpb
```

## 폴더 구성

```
zwcad_mcp_server.py               MCP 서버 본체
requirements.txt                  mcp>=1.2,<2, pywin32
test_connection.py                MCP 없이 ZWCAD COM 연결만 확인
claude_desktop_config.example.json
mcpb/manifest.json, icon.png      데스크톱 확장 매니페스트
mcpb/build_mcpb.sh                .mcpb 빌드 스크립트
lisp/mcpdump.lsp                  도면 형상 덤프용 LISP (디버깅용)
dist/ZWCAD-MCP_v1.0.0.mcpb        빌드된 설치 파일
```
