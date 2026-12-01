"""Authenticated server-to-server storage. No key or endpoint reaches browser JS."""
import base64
import hashlib
import hmac
import io
import json
import os
import secrets
import time
import tomllib
import urllib.request
import zipfile
from pathlib import Path


def config():
    values={}
    file=Path(__file__).parent/'.streamlit/secrets.toml'
    if file.exists():
        values.update(tomllib.loads(file.read_text(encoding='utf-8')).get('storage',{}))
    try:
        import streamlit as st
        values.update(dict(st.secrets.get('storage',{})))
    except (ImportError,FileNotFoundError):
        pass
    return {'url':os.environ.get('SURVEY_STORAGE_URL',values.get('url','')),
            'key':os.environ.get('SURVEY_STORAGE_KEY',values.get('key',''))}


def enabled():
    c=config()
    return bool(c['url'] and c['key'])


def call(action,**kwargs):
    c=config()
    if not c['url'].startswith('https://script.google.com/macros/s/') or len(c['key'])<32:
        raise RuntimeError('영구 저장소가 설정되지 않았습니다.')
    # ASCII JSON escapes make the signed byte sequence identical across Python and Apps Script.
    payload=json.dumps({'action':action,**kwargs},ensure_ascii=True,separators=(',',':'),allow_nan=False)
    ts=int(time.time());nonce=secrets.token_hex(16)
    signature=hmac.new(c['key'].encode(),f'{ts}.{nonce}.{payload}'.encode(),hashlib.sha256).hexdigest()
    envelope=json.dumps({'ts':ts,'nonce':nonce,'payload':payload,'signature':signature}).encode()
    request=urllib.request.Request(c['url'],data=envelope,headers={'Content-Type':'application/json'})
    try:
        with urllib.request.urlopen(request,timeout=90) as response:
            answer=json.load(response)
    except Exception as exc:
        raise RuntimeError('저장 서버에 연결하지 못했습니다. 창을 닫거나 새로고침하지 말고 운영자에게 알려 주세요.') from exc
    if not answer.get('ok'):
        raise ValueError('저장 서버가 요청을 거부했습니다: '+str(answer.get('error','unknown')))
    return answer['result']


def validate_pptx(content):
    if not 100<=len(content)<=20*1024*1024:
        raise ValueError('PPTX 파일은 최대 20MB까지 제출할 수 있습니다.')
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as archive:
            names=set(archive.namelist())
            if not {'[Content_Types].xml','ppt/presentation.xml'}<=names:
                raise ValueError('PowerPoint PPTX 형식의 파일을 제출해 주세요.')
    except zipfile.BadZipFile as exc:
        raise ValueError('열 수 없는 PPTX 파일입니다. PowerPoint에서 다시 저장해 주세요.') from exc


def upload(token,content):
    validate_pptx(content)
    return call('upload',token=token,sha256=hashlib.sha256(content).hexdigest(),content=base64.b64encode(content).decode())
