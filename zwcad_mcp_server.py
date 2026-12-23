"""
ZWCAD MCP 서버 (ZWCAD 2018 / 2019 이상)
========================================
Claude(데스크톱 앱) 등 MCP 클라이언트가 ZWCAD 2019를 COM(ActiveX) API로 제어할 수 있게 해 주는 서버.

- 실행 중인 ZWCAD에 붙고, 없으면 새로 띄웁니다.
- 좌표 단위는 도면 단위, 각도는 '도(degree)' 입니다.
- 명령어 직접 실행(send_command)은 한글판에서도 동작하도록 영문 명령 앞에 '_'를 붙이는 것을 권장합니다.

환경변수
- ZWCAD_PROGID : COM ProgID 강제 지정 (기본: ZWCAD.Application.2019 → ZWCAD.Application 순서로 시도)
"""

from __future__ import annotations

import math
import os
import time
from typing import Any, Callable

import pythoncom
import win32com.client
from mcp.server.fastmcp import FastMCP

mcp = FastMCP("zwcad")

PROGIDS = [p for p in [os.environ.get("ZWCAD_PROGID"), "ZWCAD.Application.2019", "ZWCAD.Application"] if p]

# COM이 바쁠 때 나오는 오류 코드 (ZWCAD가 명령 실행 중/대화상자 열림 등)
_BUSY_CODES = {-2147418111, -2147417846, -2147417848}  # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER, RPC_E_DISCONNECTED

_app = None


# ----------------------------------------------------------------------------
# 내부 유틸
# ----------------------------------------------------------------------------
def _com_retry(fn: Callable[[], Any], tries: int = 20, delay: float = 0.25) -> Any:
    last = None
    for _ in range(tries):
        try:
            return fn()
        except pythoncom.com_error as e:  # type: ignore[attr-defined]
            last = e
            if e.args and e.args[0] in _BUSY_CODES:
                time.sleep(delay)
                continue
            raise
    raise RuntimeError(f"ZWCAD가 응답하지 않습니다(바쁨). 명령 실행 중이거나 대화상자가 열려 있는지 확인하세요: {last}")


def app():
    """ZWCAD Application 객체 (연결이 끊겼으면 재연결)."""
    global _app
    pythoncom.CoInitialize()
    if _app is not None:
        try:
            _ = _app.Name
            return _app
        except Exception:
            _app = None
    errors = []
    for pid in PROGIDS:
        try:
            _app = win32com.client.GetActiveObject(pid)
            return _app
        except Exception as e:
            errors.append(f"{pid}: {e}")
    for pid in PROGIDS:
        try:
            _app = win32com.client.Dispatch(pid)
            _app.Visible = True
            # 시작 대기
            for _ in range(120):
                try:
                    if _app.Documents.Count >= 0:
                        break
                except Exception:
                    time.sleep(0.5)
            return _app
        except Exception as e:
            errors.append(f"{pid}(start): {e}")
    raise RuntimeError("ZWCAD에 연결할 수 없습니다. ZWCAD 2019가 설치·실행 중인지 확인하세요.\n" + "\n".join(errors))


def doc():
    a = app()
    if _com_retry(lambda: a.Documents.Count) == 0:
        _com_retry(lambda: a.Documents.Add())
    return _com_retry(lambda: a.ActiveDocument)


def space():
    """현재 작업 공간(모델/페이퍼)."""
    d = doc()
    try:
        return d.ModelSpace if d.ActiveSpace == 1 else d.PaperSpace
    except Exception:
        return d.ModelSpace


def pt(p) -> Any:
    """[x, y] 또는 [x, y, z] → COM 3D 점 VARIANT."""
    p = list(p)
    if len(p) == 2:
        p.append(0.0)
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(v) for v in p[:3]])


def arr(values) -> Any:
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(v) for v in values])


def _r(v, nd=6):
    try:
        return round(float(v), nd)
    except Exception:
        return v


def _tup(v):
    try:
        return [_r(x) for x in v]
    except Exception:
        return v


def _set_common(ent, layer: str | None = None, color: int | None = None):
    if layer:
        _ensure_layer(layer)
        ent.Layer = layer
    if color is not None:
        try:
            ent.Color = int(color)
        except Exception:
            ent.color = int(color)
    return ent


def _ensure_layer(name: str):
    layers = doc().Layers
    try:
        return layers.Item(name)
    except Exception:
        return layers.Add(name)


def _describe(ent, detail: bool = True) -> dict:
    info: dict[str, Any] = {}
    for key, attr in (("handle", "Handle"), ("type", "ObjectName"), ("layer", "Layer")):
        try:
            info[key] = getattr(ent, attr)
        except Exception:
            pass
    try:
        info["color"] = int(ent.Color)
    except Exception:
        pass
    if not detail:
        return info
    t = info.get("type", "")
    getters: dict[str, list[str]] = {
        "AcDbLine": ["StartPoint", "EndPoint", "Length", "Angle"],
        "AcDbCircle": ["Center", "Radius"],
        "AcDbArc": ["Center", "Radius", "StartAngle", "EndAngle"],
        "AcDbPolyline": ["Coordinates", "Closed", "Length"],
        "AcDbText": ["TextString", "InsertionPoint", "Height", "Rotation"],
        "AcDbMText": ["TextString", "InsertionPoint", "Height", "Width"],
        "AcDbBlockReference": ["Name", "InsertionPoint", "Rotation", "XScaleFactor", "YScaleFactor"],
        "AcDbEllipse": ["Center", "MajorAxis", "RadiusRatio"],
        "AcDbPoint": ["Coordinates"],
    }
    for attr in getters.get(t, []):
        try:
            v = getattr(ent, attr)
            if attr in ("Angle", "StartAngle", "EndAngle", "Rotation"):
                v = math.degrees(float(v))
            info[attr] = _tup(v) if not isinstance(v, (str, bool, int, float)) else _r(v) if isinstance(v, float) else v
        except Exception:
            pass
    if "Dimension" in t:
        try:
            info["Measurement"] = _r(ent.Measurement)
        except Exception:
            pass
    if t == "AcDbBlockReference":
        try:
            if ent.HasAttributes:
                info["attributes"] = {a.TagString: a.TextString for a in ent.GetAttributes()}
        except Exception:
            pass
    try:
        mn, mx = ent.GetBoundingBox()
        info["bbox"] = [_tup(mn), _tup(mx)]
    except Exception:
        pass
    return info


def _by_handle(handle: str):
    try:
        return doc().HandleToObject(handle)
    except Exception as e:
        raise ValueError(f"핸들 '{handle}' 객체를 찾을 수 없습니다: {e}")


def _done(ent, msg: str = "생성됨") -> dict:
    return {"result": msg, **_describe(ent)}


# ----------------------------------------------------------------------------
# LISP 고속 처리 (대용량 도면용)
#   COM으로 객체를 하나씩 읽으면 수만 개 도면에서 수 분이 걸리므로,
#   개수 세기/검색/필터는 ZWCAD 안의 LISP이 처리하고 결과를 임시 파일로 받는다.
# ----------------------------------------------------------------------------
def _tmp_dir() -> str:
    import tempfile
    cands = [os.environ.get("ZWCAD_MCP_TMP"),
             os.path.join(os.environ.get("PUBLIC", r"C:\Users\Public"), "zwcad_mcp"),
             r"C:\Temp\zwcad_mcp",
             os.path.join(tempfile.gettempdir(), "zwcad_mcp"),
             os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")]
    for c in cands:
        if not c:
            continue
        try:
            c.encode("ascii")  # LISP 경로 문자열은 ASCII가 안전
        except UnicodeEncodeError:
            continue
        try:
            os.makedirs(c, exist_ok=True)
            return c
        except Exception:
            continue
    raise RuntimeError("LISP 임시 폴더를 만들 수 없습니다. 환경변수 ZWCAD_MCP_TMP에 영문 경로 폴더를 지정하세요.")


def _cancel_active_command(d, tries: int = 10) -> bool:
    """실행 중인 명령이 있으면 ESC(Ctrl+C)로 취소. 취소했으면 True."""
    try:
        if int(d.GetVariable("CMDACTIVE")) == 0:
            return False
    except Exception:
        return False
    for _ in range(tries):
        try:
            d.SendCommand(chr(3) + chr(3))
        except Exception:
            pass
        time.sleep(0.2)
        try:
            if int(d.GetVariable("CMDACTIVE")) == 0:
                return True
        except Exception:
            pass
    return True


def _lisp_run_file(body: str, params: dict[str, str] | None = None, timeout: float = 120.0) -> list[str]:
    """LISP 코드(body)를 .lsp 파일로 만들어 ZWCAD에서 load 실행하고, 코드가 파일 핸들 `zwf`에
    write-line 한 결과 줄들을 돌려준다. params는 USERS1~USERS4로 전달(한글 안전)."""
    d = doc()
    tmp = _tmp_dir()
    tag = str(time.time_ns())
    out_path = os.path.join(tmp, f"out_{tag}.txt").replace("\\", "/")
    lsp_path = os.path.join(tmp, f"job_{tag}.lsp").replace("\\", "/")
    marker = f"__MCP_DONE_{tag}__"
    _cancel_active_command(d)
    # ZWCAD 2018은 빈 문자열 설정을 거부하므로 '~'를 '비어 있음' 표시로 사용
    for i in range(1, 5):
        d.SetVariable(f"USERS{i}", "~")
    for k, v in (params or {}).items():  # 예: {"USERS1": "레이어명"}
        d.SetVariable(k, str(v) if str(v) != "" else "~")
    d.SetVariable("USERS5", "__MCP_PENDING__")
    code = (
        "(progn\n"
        "  (setq zwold *error*)\n"
        "  (defun *error* (zm) (if zwf (progn (write-line (strcat \"__ERR__|\" zm) zwf) (close zwf) (setq zwf nil)))"
        f' (setvar "USERS5" "{marker}") (setq *error* zwold) (princ))\n'
        f'  (setq zwf (open "{out_path}" "w"))\n'
        f"  {body}\n"
        "  (close zwf) (setq zwf nil)\n"
        "  (setq *error* zwold)\n"
        f'  (setvar "USERS5" "{marker}")\n'
        "  (princ))\n"
    )
    try:
        data = code.encode("ascii")
    except UnicodeEncodeError:
        data = code.encode("cp949")  # 한글이 든 LISP은 ZWCAD 기본(ANSI) 인코딩으로
    with open(lsp_path, "wb") as fh:
        fh.write(data)
    _com_retry(lambda: d.SendCommand(f'(load "{lsp_path}") '))
    t0 = time.time()
    while time.time() - t0 < timeout:
        try:
            if d.GetVariable("USERS5") == marker:
                break
        except pythoncom.com_error:  # type: ignore[attr-defined]
            pass
        time.sleep(0.15)
    else:
        raise RuntimeError("LISP 처리 시간 초과. ZWCAD 명령줄에 오류가 있는지 확인하세요.")
    raw = open(out_path, "rb").read()
    for enc in ("utf-8", "cp949"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = raw.decode("cp949", errors="replace")
    for p in (out_path, lsp_path):
        try:
            os.remove(p)
        except Exception:
            pass
    lines = [ln for ln in text.splitlines() if ln.strip()]
    errs = [ln.split("|", 1)[1] for ln in lines if ln.startswith("__ERR__|")]
    if errs:
        raise RuntimeError(f"LISP 오류: {errs[0]}")
    return lines


# AcDb 클래스명 → DXF 객체명 (LISP 필터용)
_DXF_NAMES = {
    "acdbline": "LINE", "acdbcircle": "CIRCLE", "acdbarc": "ARC", "acdbpolyline": "LWPOLYLINE",
    "acdb2dpolyline": "POLYLINE", "acdb3dpolyline": "POLYLINE", "acdbtext": "TEXT", "acdbmtext": "MTEXT",
    "acdbblockreference": "INSERT", "acdbhatch": "HATCH", "acdbellipse": "ELLIPSE", "acdbpoint": "POINT",
    "acdbspline": "SPLINE", "acdbleader": "LEADER", "acdbsolid": "SOLID", "acdbattributedefinition": "ATTDEF",
    "acdbrotateddimension": "DIMENSION", "acdbaligneddimension": "DIMENSION",
    "acdbradialdimension": "DIMENSION", "acdbdiametricdimension": "DIMENSION",
}

_LISP_SS = (
    '(setq zss (ssget "_X" (append (list (cons 410 (if (= (getvar "USERS3") "P") (getvar "CTAB") "Model")))'
    ' (if (/= (getvar "USERS1") "~") (list (cons 8 (getvar "USERS1"))))'
    ' (if (/= (getvar "USERS2") "~") (list (cons 0 (getvar "USERS2")))))))'
)


# ----------------------------------------------------------------------------
# 상태 / 문서
# ----------------------------------------------------------------------------
@mcp.tool()
def get_status() -> dict:
    """ZWCAD 연결 상태, 버전, 열린 도면 목록, 활성 도면 정보를 반환합니다. 작업 시작 전 먼저 호출하세요."""
    a = app()
    d = doc()
    docs = []
    for i in range(a.Documents.Count):
        x = a.Documents.Item(i)
        docs.append({"name": x.Name, "path": x.FullName})
    info = {
        "application": a.Name,
        "version": a.Version,
        "documents": docs,
        "active": d.Name,
        "active_path": d.FullName,
        "active_layer": d.ActiveLayer.Name,
        "modelspace_count": d.ModelSpace.Count,
    }
    for var in ("INSUNITS", "EXTMIN", "EXTMAX", "LUNITS", "DIMSCALE"):
        try:
            v = d.GetVariable(var)
            info[var] = _tup(v) if not isinstance(v, (str, int, float)) else v
        except Exception:
            pass
    return info


@mcp.tool()
def new_drawing(template: str = "") -> dict:
    """새 도면을 만듭니다. template에 .dwt 경로를 주면 그 템플릿으로 생성합니다."""
    a = app()
    d = _com_retry(lambda: a.Documents.Add(template) if template else a.Documents.Add())
    return {"result": "새 도면 생성", "name": d.Name}


@mcp.tool()
def open_drawing(path: str, read_only: bool = False) -> dict:
    """DWG/DXF 파일을 엽니다. path는 Windows 절대 경로."""
    a = app()
    d = _com_retry(lambda: a.Documents.Open(path, read_only))
    return {"result": "열림", "name": d.Name, "path": d.FullName}


@mcp.tool()
def activate_drawing(name: str) -> dict:
    """열려 있는 도면 중 이름(예: 'Drawing1.dwg')으로 활성 도면을 바꿉니다."""
    a = app()
    for i in range(a.Documents.Count):
        x = a.Documents.Item(i)
        if x.Name.lower() == name.lower():
            x.Activate()
            return {"result": "활성화", "name": x.Name}
    raise ValueError(f"열린 도면 중 '{name}'을 찾지 못했습니다.")


@mcp.tool()
def save_drawing(path: str = "", version: str = "") -> dict:
    """활성 도면을 저장합니다. path를 주면 다른 이름으로 저장(.dwg/.dxf).
    version: 'R2018','R2013','R2010','R2007','R2004','R2000' 중 선택(선택 사항, 다른 이름 저장 시)."""
    d = doc()
    if not path:
        _com_retry(lambda: d.Save())
        return {"result": "저장됨", "path": d.FullName}
    is_dxf = path.lower().endswith(".dxf")
    codes = {  # AcSaveAsType
        "R2000": (12, 13), "R2004": (24, 25), "R2007": (36, 37),
        "R2010": (48, 49), "R2013": (60, 61), "R2018": (64, 65),
    }
    if version and version.upper() in codes:
        t = codes[version.upper()][1 if is_dxf else 0]
        _com_retry(lambda: d.SaveAs(path, t))
    else:
        _com_retry(lambda: d.SaveAs(path))
    return {"result": "다른 이름으로 저장됨", "path": d.FullName}


@mcp.tool()
def close_drawing(save: bool = False) -> dict:
    """활성 도면을 닫습니다. save=True면 저장 후 닫습니다."""
    d = doc()
    name = d.Name
    _com_retry(lambda: d.Close(save))
    return {"result": "닫힘", "name": name}


# ----------------------------------------------------------------------------
# 그리기
# ----------------------------------------------------------------------------
@mcp.tool()
def draw_line(start: list[float], end: list[float], layer: str = "", color: int | None = None) -> dict:
    """직선을 그립니다. start/end = [x, y] 또는 [x, y, z]. color는 ACI 색번호(1빨강 2노랑 3초록 4청록 5파랑 6자홍 7흰/검, 256=ByLayer)."""
    e = _com_retry(lambda: space().AddLine(pt(start), pt(end)))
    return _done(_set_common(e, layer, color))


@mcp.tool()
def draw_polyline(points: list[list[float]], closed: bool = False, layer: str = "", color: int | None = None,
                  width: float = 0.0) -> dict:
    """2D 폴리선(LWPOLYLINE)을 그립니다. points = [[x,y], [x,y], ...]. closed=True면 닫힌 도형."""
    flat = []
    for p in points:
        flat += [float(p[0]), float(p[1])]
    e = _com_retry(lambda: space().AddLightWeightPolyline(arr(flat)))
    if closed:
        e.Closed = True
    if width:
        e.ConstantWidth = float(width)
    return _done(_set_common(e, layer, color))


@mcp.tool()
def draw_rectangle(corner1: list[float], corner2: list[float], layer: str = "", color: int | None = None) -> dict:
    """두 대각 꼭짓점으로 사각형(닫힌 폴리선)을 그립니다."""
    x1, y1 = corner1[0], corner1[1]
    x2, y2 = corner2[0], corner2[1]
    return draw_polyline([[x1, y1], [x2, y1], [x2, y2], [x1, y2]], True, layer, color)


@mcp.tool()
def draw_circle(center: list[float], radius: float, layer: str = "", color: int | None = None) -> dict:
    """원을 그립니다."""
    e = _com_retry(lambda: space().AddCircle(pt(center), float(radius)))
    return _done(_set_common(e, layer, color))


@mcp.tool()
def draw_arc(center: list[float], radius: float, start_angle: float, end_angle: float,
             layer: str = "", color: int | None = None) -> dict:
    """호를 그립니다. 각도는 도(degree), 반시계 방향."""
    e = _com_retry(lambda: space().AddArc(pt(center), float(radius),
                                          math.radians(start_angle), math.radians(end_angle)))
    return _done(_set_common(e, layer, color))


@mcp.tool()
def draw_ellipse(center: list[float], major_axis: list[float], ratio: float,
                 layer: str = "", color: int | None = None) -> dict:
    """타원을 그립니다. major_axis는 중심 기준 장축 끝점 벡터 [dx, dy], ratio는 단축/장축 비(0~1)."""
    e = _com_retry(lambda: space().AddEllipse(pt(center), pt(major_axis), float(ratio)))
    return _done(_set_common(e, layer, color))


@mcp.tool()
def draw_point(position: list[float], layer: str = "") -> dict:
    """점(POINT)을 찍습니다."""
    e = _com_retry(lambda: space().AddPoint(pt(position)))
    return _done(_set_common(e, layer))


@mcp.tool()
def add_text(text: str, position: list[float], height: float = 2.5, rotation: float = 0.0,
             layer: str = "", color: int | None = None, style: str = "") -> dict:
    """한 줄 문자(TEXT)를 넣습니다. 한글이 깨지면 style에 한글 폰트가 지정된 문자 스타일 이름을 주세요."""
    e = _com_retry(lambda: space().AddText(text, pt(position), float(height)))
    if rotation:
        e.Rotation = math.radians(rotation)
    if style:
        e.StyleName = style
    return _done(_set_common(e, layer, color))


@mcp.tool()
def add_mtext(text: str, position: list[float], width: float = 0.0, height: float = 2.5,
              layer: str = "", color: int | None = None, style: str = "") -> dict:
    """여러 줄 문자(MTEXT)를 넣습니다. 줄바꿈은 '\\P'. position은 왼쪽 위 기준."""
    e = _com_retry(lambda: space().AddMText(pt(position), float(width), text))
    e.Height = float(height)
    if style:
        e.StyleName = style
    return _done(_set_common(e, layer, color))


@mcp.tool()
def add_dimension(kind: str, point1: list[float], point2: list[float], text_position: list[float],
                  rotation: float = 0.0, layer: str = "") -> dict:
    """치수를 넣습니다.
    kind: 'aligned'(정렬), 'linear'(회전/수평·수직, rotation=0이면 수평, 90이면 수직).
    point1/point2 = 치수를 잴 두 점, text_position = 치수선(문자) 위치."""
    sp = space()
    if kind == "aligned":
        e = _com_retry(lambda: sp.AddDimAligned(pt(point1), pt(point2), pt(text_position)))
    elif kind == "linear":
        e = _com_retry(lambda: sp.AddDimRotated(pt(point1), pt(point2), pt(text_position), math.radians(rotation)))
    else:
        raise ValueError("kind는 'aligned' 또는 'linear'")
    return _done(_set_common(e, layer))


@mcp.tool()
def add_radial_dimension(handle: str, leader_length: float = 5.0, diameter: bool = False, layer: str = "") -> dict:
    """원/호(handle)에 반지름(R) 또는 지름(Ø) 치수를 붙입니다."""
    c = _by_handle(handle)
    cx, cy, cz = c.Center
    r = float(c.Radius)
    a = math.radians(45)
    p_on = [cx + r * math.cos(a), cy + r * math.sin(a), cz]
    sp = space()
    if diameter:
        p_opp = [cx - r * math.cos(a), cy - r * math.sin(a), cz]
        e = _com_retry(lambda: sp.AddDimDiametric(pt(p_on), pt(p_opp), float(leader_length)))
    else:
        e = _com_retry(lambda: sp.AddDimRadial(pt([cx, cy, cz]), pt(p_on), float(leader_length)))
    return _done(_set_common(e, layer))


@mcp.tool()
def insert_block(name: str, position: list[float], scale: float = 1.0, rotation: float = 0.0,
                 layer: str = "", attributes: dict[str, str] | None = None) -> dict:
    """블록을 삽입합니다. name은 도면 내 블록 이름 또는 .dwg 파일 전체 경로.
    attributes = {'TAG': '값'} 으로 속성값을 채웁니다."""
    e = _com_retry(lambda: space().InsertBlock(pt(position), name, float(scale), float(scale), float(scale),
                                               math.radians(rotation)))
    _set_common(e, layer)
    if attributes:
        try:
            for att in e.GetAttributes():
                if att.TagString in attributes:
                    att.TextString = str(attributes[att.TagString])
        except Exception:
            pass
    return _done(e)


@mcp.tool()
def add_hatch(boundary_handles: list[str], pattern: str = "ANSI31", scale: float = 1.0, angle: float = 0.0,
              layer: str = "", color: int | None = None) -> dict:
    """닫힌 경계(폴리선/원 등의 핸들 목록)에 해치를 넣습니다. pattern 예: 'SOLID', 'ANSI31', 'ANSI37'."""
    sp = space()
    ptype = 1  # acHatchPatternTypePreDefined
    h = _com_retry(lambda: sp.AddHatch(ptype, pattern, True))
    objs = [_by_handle(x) for x in boundary_handles]
    outer = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, objs)
    h.AppendOuterLoop(outer)
    if pattern.upper() != "SOLID":
        h.PatternScale = float(scale)
        h.PatternAngle = math.radians(angle)
    h.Evaluate()
    return _done(_set_common(h, layer, color))


# ----------------------------------------------------------------------------
# 조회
# ----------------------------------------------------------------------------
@mcp.tool()
def list_entities(layer: str = "", entity_type: str = "", limit: int = 100, offset: int = 0,
                  detail: bool = False, paper_space: bool = False) -> dict:
    """모델 공간(또는 paper_space=True면 현재 배치)의 객체 목록. 수만 개 도면도 빠르게 동작(LISP 필터).
    layer: 레이어 이름(와일드카드 가능: 'SENSOR*', 'A*,B*')
    entity_type: 'LINE','CIRCLE','LWPOLYLINE','TEXT','MTEXT','INSERT'(블록),'DIMENSION','HATCH' 등
                 (AcDbLine 같은 이름도 허용, 쉼표로 여러 개)
    detail=True면 좌표 등 세부 정보까지. limit/offset으로 나눠 조회하세요."""
    types = ",".join(_DXF_NAMES.get(t.strip().lower(), t.strip().upper())
                     for t in entity_type.split(",") if t.strip())
    handles = _lisp_run_file(
        _LISP_SS + "\n  (if zss (progn (setq zi 0) (repeat (sslength zss)"
        " (write-line (cdr (assoc 5 (entget (ssname zss zi)))) zwf) (setq zi (1+ zi)))))",
        {"USERS1": layer, "USERS2": types, "USERS3": "P" if paper_space else ""})
    page = handles[offset: offset + limit]
    d = doc()
    out = []
    for h in page:
        try:
            out.append(_describe(d.HandleToObject(h), detail))
        except Exception:
            out.append({"handle": h})
    nxt = offset + len(out)
    return {"matched": len(handles), "returned": len(out), "offset": offset,
            "next_offset": nxt if nxt < len(handles) else None, "entities": out}


_LISP_SUMMARY = _LISP_SS + """
  (setq zt nil zl nil zb nil)
  (if zss (progn (setq zi 0)
    (repeat (sslength zss)
      (setq ze (entget (ssname zss zi)) zi (1+ zi)
            k0 (cdr (assoc 0 ze)) k8 (cdr (assoc 8 ze)))
      (if (setq za (assoc k0 zt)) (setq zt (subst (cons k0 (1+ (cdr za))) za zt)) (setq zt (cons (cons k0 1) zt)))
      (if (setq za (assoc k8 zl)) (setq zl (subst (cons k8 (1+ (cdr za))) za zl)) (setq zl (cons (cons k8 1) zl)))
      (if (= k0 "INSERT") (progn (setq k2 (cdr (assoc 2 ze)))
        (if (setq za (assoc k2 zb)) (setq zb (subst (cons k2 (1+ (cdr za))) za zb)) (setq zb (cons (cons k2 1) zb)))))
    )))
  (foreach zx zt (write-line (strcat "T|" (car zx) "|" (itoa (cdr zx))) zwf))
  (foreach zx zl (write-line (strcat "L|" (car zx) "|" (itoa (cdr zx))) zwf))
  (foreach zx zb (write-line (strcat "B|" (car zx) "|" (itoa (cdr zx))) zwf))"""


@mcp.tool()
def summarize_drawing(paper_space: bool = False) -> dict:
    """도면 요약: 객체 종류별/레이어별 개수, 도면 범위, 블록별 삽입 개수. 수만 개 도면도 수 초 내 처리(LISP)."""
    lines = _lisp_run_file(_LISP_SUMMARY, {"USERS3": "P" if paper_space else ""})
    by_type: dict[str, int] = {}
    by_layer: dict[str, int] = {}
    blocks: dict[str, int] = {}
    for ln in lines:
        kind, _, rest = ln.partition("|")
        name, _, n = rest.rpartition("|")
        tgt = {"T": by_type, "L": by_layer, "B": blocks}.get(kind)
        if tgt is not None and n.isdigit():
            tgt[name] = int(n)

    def srt(m):
        return dict(sorted(m.items(), key=lambda kv: -kv[1]))

    d = doc()
    return {
        "count": sum(by_type.values()), "by_type": srt(by_type), "by_layer": srt(by_layer),
        "block_inserts": srt(blocks),
        "extmin": _tup(d.GetVariable("EXTMIN")), "extmax": _tup(d.GetVariable("EXTMAX")),
    }


@mcp.tool()
def get_entity(handle: str) -> dict:
    """핸들로 객체 하나의 상세 정보를 가져옵니다."""
    return _describe(_by_handle(handle), True)


@mcp.tool()
def get_selected_entities(limit: int = 200) -> dict:
    """사용자가 ZWCAD 화면에서 미리 선택해 둔(그립이 켜진) 객체들의 정보를 가져옵니다."""
    d = doc()
    ss = d.PickfirstSelectionSet
    out = []
    for i in range(min(ss.Count, limit)):
        out.append(_describe(ss.Item(i), True))
    return {"count": ss.Count, "entities": out}


_LISP_FIND = """
  (setq zk (strcase (getvar "USERS1")) zatt (= (getvar "USERS2") "1"))
  (setq zss (ssget "_X" (list (cons 410 "Model") (cons 0 (if zatt "TEXT,MTEXT,INSERT" "TEXT,MTEXT")))))
  (defun zwm (s) (and s (wcmatch (strcase s) zk)))
  (if zss (progn (setq zi 0)
    (repeat (sslength zss)
      (setq zen (ssname zss zi) ze (entget zen) zi (1+ zi) k0 (cdr (assoc 0 ze)))
      (cond
        ((= k0 "INSERT")
          (if (= (cdr (assoc 66 ze)) 1) (progn
            (setq za (entnext zen) zhit nil)
            (while (and za (/= (cdr (assoc 0 (setq zae (entget za)))) "SEQEND"))
              (if (and (not zhit) (zwm (cdr (assoc 1 zae)))) (setq zhit (cdr (assoc 2 zae))))
              (setq za (entnext za)))
            (if zhit (write-line (strcat (cdr (assoc 5 ze)) "|" zhit) zwf)))))
        (T (setq zs "")
           (foreach zp ze (if (= (car zp) 3) (setq zs (strcat zs (cdr zp)))))
           (setq zs (strcat zs (cdr (assoc 1 ze))))
           (if (zwm zs) (write-line (cdr (assoc 5 ze)) zwf)))))))"""


@mcp.tool()
def find_text(keyword: str, limit: int = 100, include_attributes: bool = True) -> dict:
    """도면에서 TEXT/MTEXT(및 블록 속성값)에 keyword가 들어간 객체를 찾습니다(대소문자 무시, 한글 가능).
    keyword에 * ? 와일드카드를 쓰면 패턴으로, 아니면 부분일치로 찾습니다. 수만 개 도면도 빠르게 동작(LISP)."""
    pat = keyword
    if not any(c in pat for c in "*?"):
        for ch in "`#@.~[]-,":  # wcmatch 특수문자 이스케이프
            pat = pat.replace(ch, "`" + ch)
        pat = f"*{pat}*"
    lines = _lisp_run_file(_LISP_FIND, {"USERS1": pat, "USERS2": "1" if include_attributes else ""})
    d = doc()
    out = []
    for ln in lines[:limit]:
        h, _, tag = ln.partition("|")
        try:
            item = _describe(d.HandleToObject(h), True)
        except Exception:
            item = {"handle": h}
        if tag:
            item["matched_tag"] = tag
        out.append(item)
    return {"count": len(lines), "returned": len(out), "results": out}


# ----------------------------------------------------------------------------
# 수정
# ----------------------------------------------------------------------------
@mcp.tool()
def modify_entity(handle: str, layer: str = "", color: int | None = None, text: str = "",
                  linetype: str = "", properties: dict[str, Any] | None = None) -> dict:
    """객체 속성 변경. layer/color/text(문자 내용)/linetype 지정.
    properties = {'Radius': 10, 'Height': 3.5 ...} 로 COM 속성을 직접 설정할 수도 있습니다(각도 속성은 라디안)."""
    e = _by_handle(handle)
    _set_common(e, layer or None, color)
    if text:
        e.TextString = text
    if linetype:
        e.Linetype = linetype
    for k, v in (properties or {}).items():
        if isinstance(v, list):
            v = pt(v)
        setattr(e, k, v)
    e.Update()
    return _done(e, "수정됨")


@mcp.tool()
def set_block_attributes(handle: str, attributes: dict[str, str]) -> dict:
    """블록 참조(handle)의 속성값을 바꿉니다. attributes = {'TAG': '새 값'}."""
    e = _by_handle(handle)
    changed = []
    for a in e.GetAttributes():
        if a.TagString in attributes:
            a.TextString = str(attributes[a.TagString])
            changed.append(a.TagString)
    e.Update()
    return {"result": "속성 변경", "changed": changed, **_describe(e)}


@mcp.tool()
def transform_entities(handles: list[str], operation: str, base_point: list[float] | None = None,
                       to_point: list[float] | None = None, angle: float = 0.0, factor: float = 1.0,
                       mirror_point2: list[float] | None = None) -> dict:
    """여러 객체를 변환합니다.
    operation:
      'move'   : base_point → to_point 로 이동
      'copy'   : base_point → to_point 로 복사 (새 핸들 반환)
      'rotate' : base_point 기준 angle(도) 회전
      'scale'  : base_point 기준 factor 배율
      'mirror' : base_point~mirror_point2 를 대칭축으로 대칭 복사 (새 핸들 반환)
    """
    new_handles = []
    for h in handles:
        e = _by_handle(h)
        if operation == "move":
            e.Move(pt(base_point), pt(to_point))
        elif operation == "copy":
            c = e.Copy()
            c.Move(pt(base_point), pt(to_point))
            new_handles.append(c.Handle)
        elif operation == "rotate":
            e.Rotate(pt(base_point), math.radians(angle))
        elif operation == "scale":
            e.ScaleEntity(pt(base_point), float(factor))
        elif operation == "mirror":
            m = e.Mirror(pt(base_point), pt(mirror_point2))
            new_handles.append(m.Handle)
        else:
            raise ValueError("operation은 move/copy/rotate/scale/mirror 중 하나")
    return {"result": operation, "count": len(handles), "new_handles": new_handles}


@mcp.tool()
def offset_entity(handle: str, distance: float) -> dict:
    """선/원/호/폴리선을 distance만큼 간격띄우기(양수/음수로 방향 결정). 새 객체 핸들 반환."""
    e = _by_handle(handle)
    res = e.Offset(float(distance))
    return {"result": "간격띄우기", "new_handles": [x.Handle for x in res]}


@mcp.tool()
def delete_entities(handles: list[str]) -> dict:
    """핸들 목록의 객체를 삭제합니다."""
    ok, fail = [], []
    for h in handles:
        try:
            _by_handle(h).Delete()
            ok.append(h)
        except Exception as ex:
            fail.append({"handle": h, "error": str(ex)})
    return {"deleted": ok, "failed": fail}


# ----------------------------------------------------------------------------
# 레이어
# ----------------------------------------------------------------------------
@mcp.tool()
def list_layers() -> dict:
    """레이어 목록과 상태(색, 켜짐, 동결, 잠금, 선종류)."""
    d = doc()
    out = []
    for i in range(d.Layers.Count):
        l = d.Layers.Item(i)
        item = {"name": l.Name}
        for k, attr in (("color", "Color"), ("on", "LayerOn"), ("frozen", "Freeze"), ("locked", "Lock"),
                        ("linetype", "Linetype")):
            try:
                item[k] = getattr(l, attr)
            except Exception:
                pass
        out.append(item)
    return {"current": d.ActiveLayer.Name, "layers": out}


@mcp.tool()
def set_layer(name: str, color: int | None = None, linetype: str = "", on: bool | None = None,
              frozen: bool | None = None, locked: bool | None = None, make_current: bool = False) -> dict:
    """레이어를 만들거나(없으면) 속성을 바꿉니다. make_current=True면 현재 레이어로 지정."""
    d = doc()
    l = _ensure_layer(name)
    if color is not None:
        l.Color = int(color)
    if linetype:
        try:
            d.Linetypes.Item(linetype)
        except Exception:
            try:
                d.Linetypes.Load(linetype, "zwcadiso.lin")
            except Exception:
                d.Linetypes.Load(linetype, "acadiso.lin")
        l.Linetype = linetype
    if on is not None:
        l.LayerOn = bool(on)
    if frozen is not None:
        l.Freeze = bool(frozen)
    if locked is not None:
        l.Lock = bool(locked)
    if make_current:
        d.ActiveLayer = l
    return {"result": "레이어 설정", "name": l.Name, "current": d.ActiveLayer.Name}


# ----------------------------------------------------------------------------
# 화면 / 시스템변수 / 명령
# ----------------------------------------------------------------------------
@mcp.tool()
def zoom(mode: str = "extents", center: list[float] | None = None, magnify: float = 1.0,
         corner1: list[float] | None = None, corner2: list[float] | None = None) -> dict:
    """화면 줌. mode: 'extents'(전체), 'all', 'window'(corner1~corner2), 'center'(center, magnify=높이)."""
    a = app()
    if mode == "extents":
        a.ZoomExtents()
    elif mode == "all":
        a.ZoomAll()
    elif mode == "window":
        a.ZoomWindow(pt(corner1), pt(corner2))
    elif mode == "center":
        a.ZoomCenter(pt(center), float(magnify))
    else:
        raise ValueError("mode는 extents/all/window/center")
    return {"result": f"zoom {mode}"}


@mcp.tool()
def regen() -> dict:
    """도면 재생성(REGEN)."""
    doc().Regen(1)
    return {"result": "regen"}


@mcp.tool()
def get_variable(name: str) -> dict:
    """시스템 변수 값 조회(예: 'INSUNITS', 'LTSCALE', 'DIMSCALE', 'CLAYER')."""
    v = doc().GetVariable(name)
    return {"name": name, "value": _tup(v) if not isinstance(v, (str, int, float)) else v}


@mcp.tool()
def set_variable(name: str, value: Any) -> dict:
    """시스템 변수 값 설정."""
    d = doc()
    if isinstance(value, list):
        value = pt(value)
    d.SetVariable(name, value)
    v = d.GetVariable(name)
    return {"name": name, "value": _tup(v) if not isinstance(v, (str, int, float)) else v}


@mcp.tool()
def send_command(command: str) -> dict:
    """ZWCAD 명령줄에 문자열을 그대로 보냅니다(다른 도구로 안 되는 작업용).
    - 명령 끝에는 공백 또는 '\\n'(엔터)을 넣으세요. 예: '_ZOOM _E ', '_PURGE _A * _N '
    - 한글판에서도 동작하도록 영문 명령 앞에 '_'를 붙이세요.
    - 사용자 입력을 기다리는 명령은 피하세요(ZWCAD가 멈춘 상태가 됩니다)."""
    d = doc()
    if not command.endswith((" ", "\n")):
        command += "\n"
    _com_retry(lambda: d.SendCommand(command))
    return {"result": "전송됨", "command": command}


@mcp.tool()
def run_lisp(expression: str, timeout: float = 60.0) -> dict:
    """AutoLISP 식을 실행하고 결과를 문자열로 돌려받습니다. 여러 식은 (progn ...)으로 묶으세요.
    결과가 길어도 되고 한글도 됩니다. 식 안에서 (write-line "..." zwf)로 여러 줄을 출력할 수도 있습니다.
    예: '(getvar "DWGNAME")', '(sslength (ssget "_X" (list (cons 0 "INSERT"))))'
    오류가 나면 LISP 오류 메시지를 돌려줍니다."""
    try:
        lines = _lisp_run_file(f"(write-line (vl-princ-to-string (progn {expression})) zwf)", timeout=timeout)
    except RuntimeError as e:
        return {"result": None, "error": str(e)}
    return {"result": lines[-1] if lines else "", "output": lines[:-1] if len(lines) > 1 else []}


@mcp.tool()
def cancel_command() -> dict:
    """ZWCAD에서 실행 중인 명령을 취소합니다(ESC). 명령이 멈춰 있을 때 사용."""
    d = doc()
    did = _cancel_active_command(d)
    return {"result": "취소함" if did else "실행 중인 명령 없음", "CMDACTIVE": int(d.GetVariable("CMDACTIVE"))}


@mcp.tool()
def undo(steps: int = 1) -> dict:
    """최근 작업을 steps번 실행취소합니다."""
    send_command(f"_UNDO {int(steps)} ")
    return {"result": f"undo {steps}"}


@mcp.tool()
def export_pdf(path: str, plot_config: str = "") -> dict:
    """현재 배치/모델을 PDF로 플롯합니다(설정은 현재 페이지 설정 사용). path는 .pdf 전체 경로.
    plot_config 생략 시 'DWG To PDF.pc5' → 'DWG To PDF.pc3' 순서로 시도."""
    d = doc()
    configs = [plot_config] if plot_config else ["DWG To PDF.pc5", "DWG To PDF.pc3"]
    errors = []
    for cfg in configs:
        try:
            if d.Plot.PlotToFile(path, cfg):
                return {"result": "PDF 출력", "path": path, "plotter": cfg}
        except Exception as e:
            errors.append(f"{cfg}: {e}")
    return {"result": "출력 실패(페이지 설정/플로터 이름 확인)", "path": path, "errors": errors}


if __name__ == "__main__":
    mcp.run()
