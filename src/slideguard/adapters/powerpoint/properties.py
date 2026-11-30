"""Optional COM-property reads that keep unknown values distinct from measured ones."""

import math
from collections.abc import Callable

_UNAVAILABLE_HRESULTS = {0x80004001, 0x80020003, 0x80020006}


# 개체 하나·슬라이드 하나만 건너뛰어도 되는 '내용' 오류 (PowerPoint가 그 개체 값을 못 줌).
# 바쁨·연결 끊김(0x8001xxxx)은 여기 없음 → 그대로 올려 보내 세션이 다시 시도하게 한다.
SKIPPABLE_CONTENT_HRESULTS = {
    0x80004005,  # E_FAIL: 일부 SmartArt·차트·OLE 개체
    0x80070057,  # E_INVALIDARG: '지정한 값이 범위를 벗어났습니다'
    0x80048240,  # PowerPoint 'Invalid request'
    0x80004001,  # E_NOTIMPL
    0x80020003,  # DISP_E_MEMBERNOTFOUND
    0x80020006,  # DISP_E_UNKNOWNNAME
    0x8002000B,  # DISP_E_BADINDEX
}


def is_skippable_content_error(error: Exception) -> bool:
    """이 COM 오류가 '그 개체만 건너뛰면 되는' 오류인지."""
    return com_hresult(error) in SKIPPABLE_CONTENT_HRESULTS


def where(error: BaseException) -> str:
    """오류가 난 코드 위치 (slideguard 파일:줄 마지막 3곳). 로그에 남겨 어느 단계에서 실패했는지 찾기 위해."""
    import traceback

    frames = [
        f"{frame.filename.replace(chr(92), '/').rsplit('/', 1)[-1]}:{frame.lineno}"
        for frame in traceback.extract_tb(error.__traceback__)
        if "slideguard" in frame.filename.replace(chr(92), "/")
    ]
    return " > ".join(frames[-3:]) or "?"


def com_hresult(error: Exception) -> int | None:
    """Office often wraps the useful SCODE in DISP_E_EXCEPTION's EXCEPINFO."""
    value = getattr(error, "hresult", None)
    if type(value) is not int:
        return None
    value &= 0xFFFFFFFF
    info = getattr(error, "excepinfo", None)
    if value == 0x80020009 and isinstance(info, tuple) and len(info) > 5 and type(info[5]) is int:
        return info[5] & 0xFFFFFFFF
    return value


def indexed_property(obj, name: str, *indices):
    """Read Office's indexed PROPERTYGET without calling its returned object.

    Late-bound TextRange2.Runs is a property, unlike PowerPoint TextRange.Runs.
    The regular Python-call path remains available for plain test implementations.
    """
    ole = getattr(obj, "_oleobj_", None)
    if ole is None:
        return getattr(obj, name)(*indices)
    from win32com.client import Dispatch

    result = ole.Invoke(ole.GetIDsOfNames(name), 0, 2, True, *indices)
    return Dispatch(result) if hasattr(result, "Invoke") else result


def read_optional(read: Callable, label: str, notes: list[str], *, unavailable: tuple[int, ...] = ()):
    try:
        return read()
    except (AttributeError, NotImplementedError):
        pass
    except Exception as error:
        if com_hresult(error) not in _UNAVAILABLE_HRESULTS and com_hresult(error) not in unavailable:
            raise
    notes.append(f"{label} is unavailable; no value was inferred")
    return None


def number(value, label: str, notes: list[str], *, minimum: float | None = None) -> float | None:
    if type(value) in (int, float) and math.isfinite(value) and (minimum is None or value >= minimum):
        return float(value)
    notes.append(f"{label} is unknown or invalid")
    return None


def tristate(value, label: str, notes: list[str]) -> bool | None:
    if type(value) is int and value in (-1, 0):
        return value == -1
    notes.append(f"{label} is mixed or unknown")
    return None
