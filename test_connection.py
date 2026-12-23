"""ZWCAD 2019 COM 연결 테스트 (MCP 없이 단독 실행)."""
import sys
sys.path.insert(0, __import__("os").path.dirname(__file__))
import zwcad_mcp_server as z

info = z.get_status()
print("연결 성공:", info["application"], info["version"])
print("활성 도면:", info["active"], "/ 객체 수:", info["modelspace_count"])
if "--draw" in sys.argv:
    r = z.draw_rectangle([0, 0], [100, 50], layer="MCP_TEST", color=3)
    t = z.add_text("MCP OK", [10, 20], 8, layer="MCP_TEST")
    z.zoom("extents")
    print("테스트 도형 생성:", r["handle"], t["handle"])
