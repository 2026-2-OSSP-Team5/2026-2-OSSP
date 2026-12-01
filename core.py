import hashlib
import json
import os
import secrets
import sqlite3
import time
import threading
from contextlib import contextmanager
from pathlib import Path
import remote_store

_remote_cache = threading.local()

ROOT = Path(__file__).resolve().parent
DATA = Path(os.environ.get('SURVEY_DATA_DIR', ROOT / 'private_data')).resolve()


def asset(name):
    p = (ROOT / name).resolve()
    if not p.is_relative_to(ROOT / 'assets') or not p.is_file():
        raise ValueError(f'슬라이드/파일 누락 또는 잘못된 경로: {name}')
    return p


def load(name='study.json'):
    return json.loads((ROOT / name).read_text(encoding='utf-8'))


def page_paths(slide, variant):
    value = slide['image'] if variant == 'normal' else slide[variant]
    values = value if isinstance(value, list) else [value]
    if not values or any(not isinstance(v,str) or not v for v in values):
        raise ValueError('자료 페이지 경로가 올바르지 않습니다.')
    return values


def asset_bytes(path, manifest):
    content = asset(path).read_bytes()
    expected = manifest.get('asset_sha256', {}).get(path)
    if expected and hashlib.sha256(content).hexdigest() != expected:
        raise ValueError('발급된 평가 링크의 자료와 현재 이미지가 다릅니다. 운영자에게 알려 주세요.')
    return content


def validate(m, require_gold=False):
    errors = []
    if not m.get('reviewed'):
        errors.append('운영자의 최종 검토(reviewed)가 필요합니다.')
    ids = set()
    for s in m['e1']:
        ids.add(s['id'])
        for c in s['claims']:
            if c.get('origin') not in ['tool', 'fake'] or not c.get('label'):
                errors.append(f"{s['id']}: 후보 분류·실제/가짜 구분 검토 필요")
            if require_gold and not isinstance(c.get('gold'),bool):
                errors.append(f"{s['id']}: 독립 평가자의 확정 정답 필요")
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
        paths = [s['image']] if 'image' in s else page_paths(s,'before') + page_paths(s,'after')
        for p in paths:
            try:
                asset_bytes(p or '',m)
            except ValueError as e:
                errors.append(str(e))
    try:
        asset_bytes(m['e2']['baseline'],m)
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
    if remote_store.enabled():
        return remote_store.call('issue',code=code,kind=kind,arm=arm,manifest=manifest)['token']
    token = secrets.token_urlsafe(32)
    with connect() as db:
        db.execute('INSERT INTO sessions VALUES(?,?,?,?,?,?)', (token, code, kind, arm, json.dumps(manifest, ensure_ascii=False), time.time()))
    return token


def session(token):
    if remote_store.enabled():
        result=remote_store.call('get',token=token)
        _remote_cache.records=(token,result['records'] if result else {})
        return {k:result[k] for k in ['code','kind','arm','manifest']} if result else None
    with connect() as db:
        row = db.execute('SELECT code,kind,arm,manifest FROM sessions WHERE token=?', (token,)).fetchone()
    return dict(zip(['code', 'kind', 'arm', 'manifest'], [*row[:3], json.loads(row[3])])) if row else None


def records(token):
    if remote_store.enabled():
        cached=getattr(_remote_cache,'records',None)
        _remote_cache.records=None
        return cached[1] if cached and cached[0]==token else (remote_store.call('get',token=token) or {}).get('records',{})
    with connect() as db:
        return {k: json.loads(v) for k, v in db.execute('SELECT key,payload FROM records WHERE token=?', (token,))}


def save(token, key, value):
    if remote_store.enabled():
        return remote_store.call('save',token=token,key=key,value=value)
    raw = json.dumps(value, ensure_ascii=False, sort_keys=True, allow_nan=False)
    with connect() as db:
        prior = db.execute('SELECT payload FROM records WHERE token=? AND key=?', (token, key)).fetchone()
        if prior:
            if prior[0] != raw:
                raise ValueError('이미 확정한 응답은 변경할 수 없습니다.')
            return
        db.execute('INSERT INTO records VALUES(?,?,?,?)', (token, key, raw, time.time()))


def upload(token,content):
    remote_store.validate_pptx(content)
    if remote_store.enabled():
        return remote_store.upload(token,content)
    folder=DATA/'uploads';folder.mkdir(exist_ok=True,parents=True)
    name=hashlib.sha256(content).hexdigest()+'.pptx'
    (folder/name).write_bytes(content)
    return {'file_id':name,'sha256':hashlib.sha256(content).hexdigest(),'size':len(content)}


def export_rows():
    if remote_store.enabled():
        return remote_store.call('export')
    with connect() as db:
        return db.execute('SELECT s.code,s.kind,s.arm,r.key,r.payload,r.received FROM records r JOIN sessions s ON s.token=r.token ORDER BY s.code,r.received').fetchall()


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
    if 'page_count' in event:
        count=event['page_count'];seen=event.get('pages_seen',[]);visits=event.get('page_visits',[])
        if not isinstance(count,int) or count<1 or not seen or any(not isinstance(p,int) or not 1<=p<=count for p in seen):
            raise ValueError('자료 페이지 기록이 올바르지 않습니다.')
        if any(not 1<=v.get('page',0)<=count or not 0<=v.get('elapsed_ms',-1)<=elapsed for v in visits):
            raise ValueError('페이지 이동 시각 기록이 올바르지 않습니다.')
    return event


def fingerprint(m):
    return hashlib.sha256(json.dumps(m, sort_keys=True, ensure_ascii=False).encode()).hexdigest()
