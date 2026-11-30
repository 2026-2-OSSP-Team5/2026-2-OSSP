import hashlib
import json
import os
import secrets
import sqlite3
import time
from contextlib import contextmanager
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DATA = Path(os.environ.get('SURVEY_DATA_DIR', ROOT / 'private_data')).resolve()


def asset(name):
    p = (ROOT / name).resolve()
    if not p.is_relative_to(ROOT / 'assets') or not p.is_file():
        raise ValueError(f'슬라이드/파일 누락 또는 잘못된 경로: {name}')
    return p


def load(name='study.json'):
    return json.loads((ROOT / name).read_text(encoding='utf-8'))


def validate(m):
    errors = []
    if not m.get('reviewed'):
        errors.append('운영자의 최종 검토(reviewed)가 필요합니다.')
    ids = set()
    for s in m['e1']:
        ids.add(s['id'])
        for c in s['claims']:
            if not isinstance(c.get('gold'), bool) or c.get('origin') not in ['tool', 'fake'] or not c.get('label'):
                errors.append(f"{s['id']}: 후보 분류·정답·실제/가짜 구분 검토 필요")
    if not m['e3']:
        errors.append('실험 3 자료가 없습니다.')
    for s in m['e3']:
        if s['id'] in ids:
            errors.append(f"{s['id']}: 실험 1과 3의 내용 노출 중복")
        if not s.get('reviewed'):
            errors.append(f"{s['id']}: 문항/정답/수정 전후 정보 보존 확인 필요")
        if not s.get('questions'):
            errors.append(f"{s['id']}: 내용 이해 문항 필요")
        for q in s.get('questions', []):
            if not q.get('stem') or not isinstance(q.get('answer'), int) or not 0 <= q['answer'] < len(q['options']):
                errors.append(f"{s['id']}: 문항과 정답 인덱스 확인 필요")
        if s['condition'] not in ['pair', 'normal']:
            errors.append('조건은 pair 또는 normal이어야 합니다.')
    seen = set()
    for s in m['e1'] + m['e3']:
        if s['id'] in seen:
            errors.append('자료 ID가 중복되었습니다: ' + s['id'])
        seen.add(s['id'])
        paths = [s['image']] if 'image' in s else [s.get('before'), s.get('after')]
        for p in paths:
            try:
                asset(p or '')
            except ValueError as e:
                errors.append(str(e))
    try:
        asset(m['e2']['baseline'])
    except ValueError as e:
        errors.append(str(e))
    return errors


@contextmanager
def connect():
    DATA.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(DATA / 'responses.sqlite3', timeout=30)
    db.execute('PRAGMA journal_mode=WAL')
    db.execute('CREATE TABLE IF NOT EXISTS sessions(token TEXT PRIMARY KEY, code TEXT UNIQUE, kind TEXT, arm TEXT, manifest TEXT, created REAL)')
    db.execute('CREATE TABLE IF NOT EXISTS records(token TEXT, key TEXT, payload TEXT, received REAL, PRIMARY KEY(token,key))')
    try:
        with db:
            yield db
    finally:
        db.close()


def issue(code, kind, arm, manifest):
    token = secrets.token_urlsafe(32)
    with connect() as db:
        db.execute('INSERT INTO sessions VALUES(?,?,?,?,?,?)', (token, code, kind, arm, json.dumps(manifest, ensure_ascii=False), time.time()))
    return token


def session(token):
    with connect() as db:
        row = db.execute('SELECT code,kind,arm,manifest FROM sessions WHERE token=?', (token,)).fetchone()
    return dict(zip(['code', 'kind', 'arm', 'manifest'], [*row[:3], json.loads(row[3])])) if row else None


def records(token):
    with connect() as db:
        return {k: json.loads(v) for k, v in db.execute('SELECT key,payload FROM records WHERE token=?', (token,))}


def save(token, key, value):
    raw = json.dumps(value, ensure_ascii=False, sort_keys=True, allow_nan=False)
    with connect() as db:
        prior = db.execute('SELECT payload FROM records WHERE token=? AND key=?', (token, key)).fetchone()
        if prior:
            if prior[0] != raw:
                raise ValueError('이미 확정한 응답은 변경할 수 없습니다.')
            return
        db.execute('INSERT INTO records VALUES(?,?,?,?)', (token, key, raw, time.time()))


def sequence(m, arm):
    # X/Y swap the version of each base slide; 1/2 reverse presentation order.
    pairs = [s['id'] for s in m['e3'] if s['condition'] == 'pair']
    out = []
    for s in m['e3']:
        variant = 'normal' if s['condition'] == 'normal' else ('before' if (pairs.index(s['id']) % 2 == 0) == arm.startswith('X') else 'after')
        out.append((s, variant))
    return out[::-1] if arm.endswith('2') else out


def check_timing(event, question):
    if not isinstance(event.get('answer'), int) or not 0 <= event['answer'] <= len(question['options']):
        raise ValueError('응답 선택지가 올바르지 않습니다.')
    elapsed, hidden = event.get('elapsed_ms'), event.get('hidden_ms')
    if not isinstance(elapsed, (int, float)) or not 0 < elapsed <= 3600000 or not isinstance(hidden, (int, float)) or not 0 <= hidden <= elapsed:
        raise ValueError('풀이시간을 확인할 수 없습니다. 운영자에게 알려 주세요.')
    if event.get('interrupted'):
        raise ValueError('문항 도중 새로고침/연결 중단이 감지되었습니다. 운영자에게 알려 주세요.')
    first, last = event.get('first_selection_ms'), event.get('last_selection_ms')
    if not isinstance(first, (int,float)) or not isinstance(last, (int,float)) or not 0 <= first <= last <= elapsed:
        raise ValueError('선택 시각 기록이 올바르지 않습니다.')
    return event


def fingerprint(m):
    return hashlib.sha256(json.dumps(m, sort_keys=True, ensure_ascii=False).encode()).hexdigest()
