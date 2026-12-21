"""本地启动器参数与基础逻辑测试。"""
from start import _build_parser, _has_core_dependencies, _port_available


def test_start_parser_defaults():
    args = _build_parser().parse_args([])
    assert args.host == "127.0.0.1"
    assert args.port == 5000
    assert args.no_browser is False
    assert args.threads == 4


def test_start_environment_and_ephemeral_port():
    assert _has_core_dependencies()
    assert _port_available("127.0.0.1", 0)
