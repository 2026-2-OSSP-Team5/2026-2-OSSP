import hashlib
import logging
import threading
from collections import OrderedDict
from collections.abc import Callable
from dataclasses import replace
from pathlib import Path
from time import perf_counter

from pptx import Presentation

from slideguard.adapters.ooxml.details import enrich_snapshot
from slideguard.application.ports import AnalysisProgress, ReadInterrupted
from slideguard.domain.models import DeckSnapshot

from .autofit import refresh_shrunk_text
from .copies import saved_pptx_copy
from .image_text import read_image_text
from .incremental import expected_changed_slides, measurement_key, slide_fingerprints
from .render import render_evidence
from .session import PowerPointReadSession, _plain_snapshot
from .snapshot import extract_snapshot

LOGGER = logging.getLogger("slideguard.reader")

# 같은 파일 내용(SHA256)을 이미 PowerPoint로 읽었으면 그 스냅샷을 다시 쓴다 (앱이 켜져 있는 동안만).
# 설정(색약 맞춤·청중·기준값 등)을 바꾸면 모든 파일을 다시 검사하는데, 바뀐 건 '판정 방법'이지
# 파일 내용이 아니라서 PowerPoint로 다시 열고 그리고 문자 인식할 필요가 없다 (몇 분 → 몇 초).
# 그림 속 글자 검사를 새로 켠 경우만 예외: 이전 스냅샷에는 문자 인식 결과가 없어서 다시 읽음.
_SNAPSHOT_CACHE: OrderedDict[tuple, tuple[DeckSnapshot, bool]] = OrderedDict()
_SNAPSHOT_CACHE_SIZE = 40
_SNAPSHOT_CACHE_LOCK = threading.Lock()


def _file_sha256(path: Path) -> str | None:
    try:
        digest = hashlib.sha256()
        with open(path, "rb") as file:
            for block in iter(lambda: file.read(1024 * 1024), b""):
                digest.update(block)
        return digest.hexdigest()
    except OSError:
        return None


def _step(stage: str, number: int, part, run, *, any_error: bool = False):
    """슬라이드 하나에 대한 보조 단계(자동 맞춤 크기·그리기·파일 보강)를 실행.

    그 단계에서 내용 오류가 나면 그 슬라이드는 그 단계 결과만 빠진 채로 계속 검사한다
    (예: 외부 엑셀에 연결된 차트가 있는 슬라이드에서 PowerPoint가 E_FAIL을 줄 때).
    PowerPoint 바쁨·연결 끊김은 그대로 올려 보내 파일 단위로 다시 시도한다.
    any_error=True(파일 보강)는 python-pptx 쪽 오류도 건너뛴다.
    """
    from .properties import is_skippable_content_error, where

    try:
        return run()
    except ReadInterrupted:
        raise
    except Exception as error:
        if not (any_error and not hasattr(error, "hresult")) and not is_skippable_content_error(error):
            raise
        LOGGER.warning(
            "READ_STEP_SKIPPED | slide=%d | step=%s | reason=%s | at=%s", number, stage, error, where(error)
        )
        return part


def clear_snapshot_cache() -> None:
    with _SNAPSHOT_CACHE_LOCK:
        _SNAPSHOT_CACHE.clear()


class PowerPointDeckReader:
    def __init__(
        self,
        session: PowerPointReadSession,
        *,
        render: bool = False,
        wants_image_text: Callable[[Path], bool] | None = None,
        baseline_provider=None,
    ):
        self._session = session
        self._render = render
        # 파일마다 '그림 속 글자 검사'를 할지 (설정에서 끄면 문자 인식 단계를 아예 건너뜀)
        self._wants_image_text = wants_image_text
        self._baseline_provider = baseline_provider
        self._slide_cache = OrderedDict()

    def read_incremental(self, path, *, should_yield=lambda: False, on_progress=None, slide_numbers=None):
        """Read changed slides; yield only between complete, detached slide measurements."""
        started = perf_counter()
        with saved_pptx_copy(path) as saved:
            wants_ocr = self._render and self._image_text_on(path)
            key = measurement_key(self._render, image_text=wants_ocr)
            fingerprints = slide_fingerprints(saved.copy_path)
            total = len(fingerprints)
            selected = tuple(range(1, total + 1) if slide_numbers is None else slide_numbers)
            if any(not 1 <= number <= total for number in selected):
                raise ValueError("Requested slide is outside the presentation")
            if self._baseline_provider is not None:
                baseline = self._baseline_provider(saved.source_path)
                if (
                    baseline is not None
                    and baseline.measurement_key == key
                    and len(baseline.slide_fingerprints) == baseline.slide_count
                ):
                    for number, (slide_id, digest) in enumerate(baseline.slide_fingerprints, 1):
                        if digest:
                            self._remember(
                                (str(saved.source_path), slide_id, digest, key),
                                replace(
                                    baseline,
                                    shapes=tuple(s for s in baseline.shapes if s.slide_number == number),
                                    slides=tuple(s for s in baseline.slides if s.number == number),
                                ),
                            )
            parts = {}
            changed = []
            reused = 0

            def progress(stage, completed=0):
                if on_progress is not None:
                    on_progress(AnalysisProgress(saved.source_path, stage, completed, len(selected), reused))

            def checkpoint():
                if should_yield():
                    raise ReadInterrupted()

            checkpoint()
            # SlideGuard가 직접 고친 슬라이드를 알려 둔 경우(쪽 나누기 등): 나머지는 ID로 다시 쓴다
            known_changes = expected_changed_slides(saved.source_path, saved.source_sha256)
            for number in selected:
                slide_id, digest = fingerprints[number - 1]
                cache_key = (str(saved.source_path), slide_id, digest, key)
                cached = self._slide_cache.get(cache_key) if digest else None
                if cached is None and known_changes is not None and str(slide_id) not in known_changes:
                    cached = self._latest_by_slide_id(str(saved.source_path), str(slide_id), key)
                    if cached is not None and digest:
                        self._remember(cache_key, cached)  # 새 지문으로도 기억 (다음 검사에서 바로 재사용)
                if cached is None:
                    changed.append(number)
                else:
                    parts[number] = replace(
                        cached,
                        shapes=tuple(replace(s, slide_number=number) for s in cached.shapes),
                        slides=tuple(replace(s, number=number) for s in cached.slides),
                    )
                    reused += 1
            progress("compare", reused)

            def extract(presentation):
                metadata = Presentation(saved.copy_path)
                for number in changed:
                    checkpoint()
                    progress(f"read:{number}", len(parts))
                    part = extract_snapshot(presentation, saved, slide_numbers=(number,))
                    if self._render:
                        part = _step(
                            "autofit", number, part, lambda part=part: refresh_shrunk_text(presentation, part)
                        )
                        progress(f"render:{number}", len(parts))
                        part = _step(
                            "render",
                            number,
                            part,
                            lambda part=part: render_evidence(
                                presentation, part, saved.copy_path.with_suffix(".png")
                            ),
                        )
                    part = _step(
                        "enrich",
                        number,
                        part,
                        lambda part=part, number=number: enrich_snapshot(
                            part, saved.copy_path, slide_numbers=(number,), presentation=metadata
                        ),
                        any_error=True,
                    )
                    parts[number] = part
                    if not wants_ocr:
                        # 다 읽은 슬라이드는 바로 기억 → 중간에 양보(중단)해도 다음에 다시 안 읽음
                        keep(number)
                    progress("read", len(parts))
                    checkpoint()
                if wants_ocr and changed:
                    # 그림 속 글자 인식은 바뀐 슬라이드를 모아 파일당 한 번만 (PowerShell 시작에만 약 1초씩 걸림).
                    # 전에는 슬라이드마다 PowerShell을 새로 띄워서 그림 많은 57쪽 문서가 1분 가까이 더 걸렸다
                    progress("ocr", len(parts))
                    together = replace(
                        parts[changed[0]],
                        shapes=tuple(s for n in changed for s in parts[n].shapes),
                        slides=tuple(s for n in changed for s in parts[n].slides),
                    )
                    recognised = read_image_text(presentation, together, saved.copy_path.parent)
                    for number in changed:
                        parts[number] = replace(
                            parts[number],
                            shapes=tuple(s for s in recognised.shapes if s.slide_number == number),
                        )
                    for number in changed:
                        keep(number)  # 문자 인식 결과까지 들어간 뒤에 기억
                return combine()

            def keep(number):
                parts[number] = _plain_snapshot(parts[number])
                slide_id, digest = fingerprints[number - 1]
                if digest:
                    self._remember((str(saved.source_path), slide_id, digest, key), parts[number])

            def combine():
                template = parts[selected[0]]
                return replace(
                    template,
                    source_path=str(saved.source_path),
                    source_sha256=saved.source_sha256,
                    slide_count=total,
                    shapes=tuple(s for n in selected for s in parts[n].shapes),
                    slides=tuple(s for n in selected for s in parts[n].slides),
                    slide_fingerprints=fingerprints if slide_numbers is None else (),
                    measurement_key=key,
                )

            if changed or not parts:
                if not parts and not changed:
                    return self.read(path)
                if self._render:
                    snapshot = self._session.read_copy(saved.copy_path, extract, discard_probe_edits=True)
                else:
                    snapshot = self._session.read_copy(saved.copy_path, extract)
            else:
                snapshot = combine()
            checkpoint()
            progress("check", len(selected))
        LOGGER.info(
            "INCREMENTAL_READ | file=%s | changed=%d reused=%d total=%d | duration=%.2fs | known_changes=%s",
            Path(path).name,
            len(changed),
            reused,
            len(selected),
            perf_counter() - started,
            "-" if known_changes is None else ",".join(sorted(known_changes)),
        )
        return snapshot

    def _latest_by_slide_id(self, source, slide_id, key):
        """같은 문서·같은 슬라이드 ID의 가장 최근 측정 (지문은 따지지 않음)."""
        for (cached_source, cached_id, _digest, cached_key), snapshot in reversed(self._slide_cache.items()):
            if cached_source == source and cached_id == slide_id and cached_key == key:
                return snapshot
        return None

    def _remember(self, key, snapshot):
        self._slide_cache[key] = snapshot
        self._slide_cache.move_to_end(key)
        # 슬라이드 수가 많은 문서도 이전 측정을 모두 기억할 수 있게 넉넉히 (예전 128장은 큰 문서에서 모자랐음)
        while len(self._slide_cache) > 2048:
            self._slide_cache.popitem(last=False)

    def read(self, path: Path) -> DeckSnapshot:
        """같은 내용을 이미 읽었으면 그 스냅샷, 아니면 PowerPoint로 읽는다."""
        wants_ocr = self._render and self._image_text_on(path)
        sha = _file_sha256(path)
        key = (str(Path(path).resolve()), sha, self._render)
        if sha is not None:
            with _SNAPSHOT_CACHE_LOCK:
                cached = _SNAPSHOT_CACHE.get(key)
            if cached is not None and (cached[1] or not wants_ocr):
                LOGGER.info(
                    "SNAPSHOT_REUSED | file=%s | 같은 내용을 이미 읽음 (설정만 바뀜)", Path(path).name
                )
                return cached[0]
        snapshot = self._read_with_powerpoint(path)
        if snapshot.source_sha256 == sha:
            with _SNAPSHOT_CACHE_LOCK:
                _SNAPSHOT_CACHE[key] = (snapshot, wants_ocr)
                _SNAPSHOT_CACHE.move_to_end(key)
                while len(_SNAPSHOT_CACHE) > _SNAPSHOT_CACHE_SIZE:
                    _SNAPSHOT_CACHE.popitem(last=False)
        return snapshot

    def _read_with_powerpoint(self, path: Path) -> DeckSnapshot:
        """읽기 단계별 시간을 slideguard.log에 READ_TIMING으로 남긴다 (어디가 느린지 찾기 위해)."""
        started = perf_counter()
        timing: dict[str, float] = {}
        stats: dict[str, int] = {}
        with saved_pptx_copy(path) as saved:
            timing["copy"] = perf_counter() - started

            def extract(presentation):
                step = perf_counter()
                snapshot = extract_snapshot(presentation, saved)
                if self._render:
                    # 자동 축소 상자는 파일에 저장된 축소 비율이 화면과 다를 수 있어 직접 계산한다
                    # (사본을 잠깐 고치므로 버리는 사본 모드에서만)
                    snapshot = _step(
                        "autofit", 0, snapshot, lambda: refresh_shrunk_text(presentation, snapshot)
                    )
                timing["extract"] = perf_counter() - step
                if self._render:
                    step = perf_counter()
                    snapshot = _step(
                        "render",
                        0,
                        snapshot,
                        lambda: render_evidence(
                            presentation, snapshot, saved.copy_path.with_suffix(".png"), stats=stats
                        ),
                    )
                    timing["render"] = perf_counter() - step
                    # 그림 속 글자 (Windows 문자 인식): 그림이 있는 슬라이드만
                    step = perf_counter()
                    if self._image_text_on(path):
                        snapshot = read_image_text(presentation, snapshot, saved.copy_path.parent)
                    timing["ocr"] = perf_counter() - step
                step = perf_counter()
                result = _step(
                    "enrich", 0, snapshot, lambda: enrich_snapshot(snapshot, saved.copy_path), any_error=True
                )
                timing["enrich"] = perf_counter() - step
                return result

            if self._render:
                snapshot = self._session.read_copy(saved.copy_path, extract, discard_probe_edits=True)
            else:
                snapshot = self._session.read_copy(saved.copy_path, extract)
        total = perf_counter() - started
        inside = sum(timing.get(key, 0.0) for key in ("extract", "render", "ocr", "enrich"))
        LOGGER.info(
            "READ_TIMING | file=%s | 복사=%.2fs PowerPoint열기·닫기=%.2fs 도형읽기=%.2fs "
            "그리기=%.2fs(슬라이드 %s장, 내보내기 %s번, 표칸 측정 %s개) 그림글자=%.2fs 파일보강=%.2fs 합계=%.2fs",
            Path(path).name,
            timing.get("copy", 0.0),
            max(total - timing.get("copy", 0.0) - inside, 0.0),
            timing.get("extract", 0.0),
            timing.get("render", 0.0),
            stats.get("slides", 0),
            stats.get("exports", 0),
            stats.get("cells", 0),
            timing.get("ocr", 0.0),
            timing.get("enrich", 0.0),
            total,
        )
        return snapshot

    def _image_text_on(self, path: Path) -> bool:
        if self._wants_image_text is None:
            return True
        try:
            return bool(self._wants_image_text(path))
        except Exception:  # noqa: BLE001 - 설정을 못 읽으면 기본(검사함)
            return True
