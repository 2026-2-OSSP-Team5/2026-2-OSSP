"""Content-addressed slide dependencies, analogous to Git's changed-file comparison."""

import hashlib
import os
import posixpath
import sys
import threading
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
CACHE_VERSION = "slide-measurements-4"


def measurement_key(render, *, image_text=False):
    # Font installation changes invalidate saved rendering measurements too.
    digest = hashlib.sha256(f"{CACHE_VERSION}:{render}:{image_text}:{sys.platform}".encode())
    if sys.platform == "win32":
        import winreg

        digest.update(str(sys.getwindowsversion()).encode())
        try:
            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
            ) as office:
                digest.update(str(winreg.QueryValueEx(office, "ClientVersionToReport")[0]).encode())
        except OSError:
            pass
    roots = [
        Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts",
        Path.home() / "AppData/Local/Microsoft/Windows/Fonts",
    ]
    for root in roots:
        if root.is_dir():
            for font in sorted(root.iterdir()):
                info = font.stat()
                digest.update(f"{font.name}:{info.st_size}:{info.st_mtime_ns}".encode())
    return digest.hexdigest()


def slide_fingerprints(path):
    """슬라이드마다 '내용 지문'을 만든다 (슬라이드 + 그 슬라이드가 쓰는 레이아웃·테마·그림 등 + 문서 설정).

    지문이 같으면 이전 측정 결과를 다시 쓰고, 다르면 그 슬라이드만 다시 읽는다 (Git의 변경 비교와 비슷).

    파일 이름은 지문에 넣지 않는다.
      PowerPoint는 저장할 때 슬라이드 파일 이름을 순서대로 다시 매긴다
      (3쪽 뒤에 슬라이드를 하나 끼우면 slide4.xml → slide5.xml …).
      예전에는 파일 이름까지 지문에 넣어서, 쪽 하나를 나누거나 끼우면 그 뒤 슬라이드가 모두
      '바뀐 것'으로 잡혀 전체를 다시 검사했다. 이제는 연결된 파일을 이름 대신 '그 파일 내용의 지문'으로
      적어 두므로(Merkle 트리), 이름만 바뀐 슬라이드는 다시 읽지 않는다.

    ZIP 압축 방식·시간, 문서 속성은 상관없다. 공유 테마·레이아웃·마스터·그림·차트가 바뀌면 그것을 쓰는
    슬라이드만 다시 읽는다. 외부 연결 자료는 내용을 확인할 수 없어 다시 쓰지 않는다(빈 지문).
    """
    with ZipFile(path) as archive:
        root = ET.fromstring(archive.read("ppt/presentation.xml"))
        slide_list = root.find("{*}sldIdLst")
        ids = list(slide_list) if slide_list is not None else []
        if slide_list is not None:
            root.remove(slide_list)
        _drop_slide_lists(root)
        global_settings = ET.tostring(root)
        relationships = ET.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
        targets = {
            r.get("Id"): posixpath.normpath(posixpath.join("ppt", r.get("Target", ""))).lstrip("/")
            for r in relationships
        }
        names = set(archive.namelist())
        raw = {}  # 파일 이름 → 파일 내용 지문 (한 번만 읽기)
        finished = {}  # 순환 없이 끝까지 계산한 파일의 지문 (다시 계산하지 않음)

        def content(part):
            if part not in raw:
                raw[part] = hashlib.sha256(archive.read(part)).digest() if part in names else b"missing"
            return raw[part]

        def visit(part, stack):
            """(지문, 외부 연결이 있는지, 순환을 끊었는지). 파일 이름 대신 내용만 쓴다."""
            if part in finished:
                return finished[part]
            if part in stack:
                # 슬라이드 ↔ 슬라이드 노트, 레이아웃 ↔ 마스터처럼 서로 가리키는 경우: 여기서 끊는다
                return b"cycle", False, True
            stack.add(part)
            digest = hashlib.sha256(content(part))
            external = cut = False
            folder, name = posixpath.split(part)
            rel_path = posixpath.join(folder, "_rels", name + ".rels")
            if rel_path in names:
                refs = sorted(ET.fromstring(archive.read(rel_path)), key=lambda ref: ref.get("Id", ""))
                for ref in refs:
                    kind = ref.get("Type", "")
                    target = ref.get("Target", "")
                    digest.update(f"{ref.get('Id')}|{kind}|{ref.get('TargetMode', '')}|".encode())
                    if ref.get("TargetMode") == "External":
                        if kind.endswith("/hyperlink"):
                            digest.update(target.encode())  # 하이퍼링크 주소는 글자 그대로
                        else:
                            external = True  # 연결된 외부 파일: 내용을 확인할 수 없음
                        continue
                    child = posixpath.normpath(posixpath.join(folder, target)).lstrip("/")
                    child_digest, child_external, child_cut = visit(child, stack)
                    digest.update(child_digest)
                    external = external or child_external
                    cut = cut or child_cut
            stack.discard(part)
            result = digest.digest(), external, cut
            if not cut:
                # 순환을 끊은 결과는 어디서 출발했는지에 따라 달라지므로 기억하지 않는다
                finished[part] = result
            return result

        # 문서 전체에 공유되는 테마·설정 (슬라이드와 직접 연결되지 않아도 모든 슬라이드에 영향)
        shared = hashlib.sha256(global_settings)
        shared_external = False
        for ref in sorted(relationships, key=lambda ref: ref.get("Id", "")):
            if ref.get("Type", "").endswith(
                ("/slide", "/notesMaster", "/handoutMaster", "/viewProps", "/printerSettings")
            ):
                continue
            shared.update(f"{ref.get('Id')}|{ref.get('Type')}|".encode())
            if ref.get("TargetMode") == "External":
                shared_external = True
                continue
            part_digest, part_external, _ = visit(targets[ref.get("Id")], set())
            shared.update(part_digest)
            shared_external = shared_external or part_external
        shared_digest = shared.digest()

        result = []
        for entry in ids:
            part_digest, external, _ = visit(targets[entry.get(REL)], set())
            digest = hashlib.sha256(shared_digest + part_digest).hexdigest()
            # 빈 지문 = 확인할 수 없는 외부 자료가 있으니 항상 다시 측정
            result.append((entry.get("id"), "" if external or shared_external else digest))
        return tuple(result)


def _drop_slide_lists(root):
    """문서 설정에서 '슬라이드 목록'만 뺀다 (구역(섹션)·재구성한 쇼에 적힌 슬라이드 번호 목록).

    슬라이드를 하나 끼우면 이 목록이 바뀌는데, 그 때문에 모든 슬라이드를 다시 검사할 필요는 없다.
    """
    for parent in list(root.iter()):
        for child in list(parent):
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "custShowLst":
                parent.remove(child)
            elif tag == "ext" and any(item.tag.endswith("}sectionLst") for item in child):
                parent.remove(child)
    for parent in list(root.iter()):
        for child in list(parent):
            if child.tag.endswith("}extLst") and len(child) == 0:
                parent.remove(child)  # 구역만 있던 확장 목록은 통째로 비었으므로 뺀다


# ---------------------------------------------------------------- 우리가 직접 바꾼 슬라이드 알림
# 쪽 나누기처럼 SlideGuard가 문서를 고치고 저장할 때는 '어느 슬라이드를 바꿨는지' 정확히 안다.
# 그 정보를 읽기 단계에 알려 주면, 지문 비교가 어떤 이유로 어긋나더라도
# 나머지 슬라이드는 슬라이드 ID로 이전 측정을 그대로 다시 쓴다 (바꾼 슬라이드만 다시 읽음).

_EXPECTED: dict[str, tuple[frozenset[str], str | None]] = {}
_EXPECTED_LOCK = threading.Lock()


def _path_key(path) -> str:
    return os.path.normcase(os.path.abspath(str(path)))


def expect_changed_slides(path, changed_ids, sha256: str | None = None) -> None:
    """path 문서에서 changed_ids 슬라이드만 바뀌었다고 알린다.

    sha256: 저장한 뒤 파일 지문. None이면 '다음에 저장되는 판'에 적용한다 (저장 전에 미리 알릴 때).
    """
    with _EXPECTED_LOCK:
        _EXPECTED[_path_key(path)] = (frozenset(str(item) for item in changed_ids), sha256)


def expected_changed_slides(path, sha256: str) -> frozenset[str] | None:
    """이 판(sha256)에 대해 알려 둔 '바뀐 슬라이드 ID' 목록. 없으면 None."""
    with _EXPECTED_LOCK:
        item = _EXPECTED.get(_path_key(path))
    if item is None:
        return None
    changed, expected_sha = item
    if expected_sha is not None and expected_sha != sha256:
        return None
    return changed
