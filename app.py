import base64
import hashlib
import json
import mimetypes
import os
import secrets
import time
from pathlib import Path

import streamlit as st
import streamlit.components.v2 as components

import core

st.set_page_config(page_title='슬라이드 평가', layout='wide')
@st.cache_resource
def register_timer(source_hash):
    return components.component('slide_question_timer', html='<div id="trial"></div>', css='@media (max-width:900px){#trial{grid-template-columns:1fr!important}#trial img{max-height:45vh!important}}', js=(core.ROOT / 'timer.js').read_text(encoding='utf-8'))


timer = register_timer(hashlib.sha256((core.ROOT/'timer.js').read_bytes()).hexdigest())
RATE = ['1 매우 어려움', '2 어려움', '3 보통', '4 쉬움', '5 매우 쉬움']


def put(key, value):
    if demo:
        rec[key] = value
    else:
        try:
            core.save(token, key, value)
        except (ValueError,RuntimeError) as error:
            st.error(str(error))
            st.button('저장 다시 시도',key='retry-'+key)
            st.stop()
    st.rerun()


def image(path):
    st.image(core.asset_bytes(path,m), width='stretch')


def images_for(slide, variant):
    return ['data:'+mimetypes.guess_type(path)[0]+';base64,'+base64.b64encode(core.asset_bytes(path,m)).decode() for path in core.page_paths(slide,variant)]


def question(label, choices, key):
    return st.radio(label, choices, index=None, key=key)


def survey(title, fields, key):
    st.subheader(title)
    with st.form(key):
        values = {}
        for name, label, choices in fields:
            values[name] = question(label, choices, key+name) if choices else st.text_area(label, key=key+name)
        if st.form_submit_button('확정하고 다음으로'):
            if any(v is None or v == '' for v in values.values()):
                st.error('모든 항목에 응답해 주세요. 해당하지 않으면 ‘없음’이라고 적어 주세요.')
            else:
                put(key, values)


token = st.query_params.get('t', '')
if os.environ.get('SURVEY_DEMO_ONLY') == '1' and token:
    st.info('이 주소는 설문 확인용입니다. 실제 실험 참여는 운영자가 배부한 본 실험 주소를 사용하세요.')
    st.stop()
demo = not token
if demo:
    st.warning('설문 검토·체험용입니다. 입력은 연구 데이터에 저장되지 않습니다.')
    kind = st.sidebar.selectbox('확인할 절차', ['외부 평가(실험 1 → 3)', '팀 내부 진단 평가', 'PPT 수정 작업', '결과물 평가', '자료·문항 검토'])
    arms = {'PPT 수정 작업':['A','B'], '팀 내부 진단 평가':['INTERNAL'], '결과물 평가':['BLIND']}.get(kind, ['X1','Y1','X2','Y2'])
    arm = st.sidebar.selectbox('운영자 확인용 배정', arms)
    kinds = {'외부 평가(실험 1 → 3)':'audience', '팀 내부 진단 평가':'internal', 'PPT 수정 작업':'editor', '결과물 평가':'reviewer','자료·문항 검토':'materials'}
    s = {'code':'DEMO', 'kind':kinds[kind], 'arm':arm, 'manifest':core.load('demo.json')}
    if st.sidebar.button('체험 초기화'):
        st.session_state.clear()
        st.rerun()
    token = 'demo-' + st.session_state.setdefault('demo_nonce', secrets.token_hex(8)) + '-' + s['kind'] + arm
    rec = st.session_state.setdefault('demo_buckets', {}).setdefault(token, {})
else:
    try:
        s = core.session(token)
    except (RuntimeError,ValueError):
        st.error('저장 서버에 연결하지 못했습니다. 잠시 후 다시 접속하거나 운영자에게 알려 주세요.')
        st.stop()
    if not s:
        st.error('운영자가 발급한 개인별 참여 링크를 확인해 주세요.')
        st.stop()
    rec = core.records(token)
    if not s['manifest'].get('reviewed'):
        st.error('평가 자료를 준비 중입니다.')
        st.stop()
m, kind, arm = s['manifest'], s['kind'], s['arm']
st.title('슬라이드 평가')
st.caption('참가자 코드: '+s['code'])
if kind=='materials':
    st.subheader('운영자 자료·문항 검토')
    st.write('참가자 평가와 별도인 검토 화면입니다. 실제 참가자에게는 같은 원본의 한 버전만 제시합니다.')
    options={r['id']:r for r in m['e3']}
    selected=st.selectbox('검토할 자료',list(options),format_func=lambda sid:sid+' · '+options[sid].get('title',''))
    slide=options[selected]
    if slide['condition']=='pair':
        left,right=st.columns(2)
        with left:
            st.markdown('**수정 전**')
            for path in core.page_paths(slide,'before'):image(path)
        with right:
            st.markdown('**도구 수정 후 · 전체 페이지**')
            for path in core.page_paths(slide,'after'):image(path)
    else:
        st.markdown('**정상 참고 자료**');image(slide['image'])
    for q in slide['questions']:
        st.markdown('**'+q['id']+' · '+q['stem']+'**')
        st.write(' / '.join(q['options'])+' / 모르겠어요')
    st.caption('정답은 공개 저장소와 이 검토 화면에 표시하지 않습니다. 운영자용 정답표에서 확인합니다.')
    st.stop()
if 'consent' not in rec:
    st.write('익명 코드, 답변, 응답 소요시간, 자료 페이지 이동과 탭 이탈 여부를 연구 목적으로 기록합니다. PPT 수정 작업 참가자는 수정 PPTX도 제출합니다. 응답과 제출 파일은 연구팀의 비공개 Google Drive에 저장하며, 이름과 이메일은 묻지 않습니다. 언제든 창을 닫아 중단할 수 있습니다.')
    st.write('내용 이해 평가는 PC에서 진행하며, 답변 중 새로고침하거나 이전 자료로 돌아가지 마세요.')
    with st.form('consent'):
        agreed = st.checkbox('안내를 이해했으며 참여에 동의합니다.')
        experience = question('PowerPoint 제작 경험', ['없음','학기당 1회 이하','월 1~3회','주 1회 이상'], 'experience')
        exposure = question('평가 자료를 이전에 본 적이 있나요?', ['없음','있음','기억나지 않음'], 'exposure')
        if st.form_submit_button('참여 시작'):
            if agreed and experience and exposure:
                put('consent', {'experience':experience, 'prior_exposure':exposure, 'manifest_hash':core.fingerprint(m)})
            else:
                st.error('동의와 사전 질문을 확인해 주세요.')
    st.stop()

if kind in ['audience', 'internal']:
    for i, slide in enumerate(m['e1']):
        key = 'e1:'+slide['id']
        if key in rec:
            continue
        st.subheader(f'읽기 불편한 부분 평가 · 자료 {i+1}/{len(m["e1"])}')
        st.write('A·B·C는 위치 표시입니다. 문제 설명이 맞을 수도, 틀릴 수도 있습니다.')
        image(slide['image'])
        fields = []
        for c in slide['claims']:
            st.markdown('**'+c['region']+' · '+c['claim']+'**')
            st.write('제안: '+c['fix'])
            if c.get('label'):
                st.write('문제 유형: '+c['label'])
            fields.append((c['id']+'_valid', c['region']+' 위치에 설명한 문제가 실제로 있다고 생각하나요?', ['맞아요','아니에요','모르겠어요']))
            fields.append((c['id']+'_apply', c['region']+'의 수정 제안을 적용하겠나요?', ['적용하겠음','적용하지 않겠음','모르겠어요']))
            if kind == 'internal':
                st.write('도구 분류: '+(c.get('label') or '운영자가 실제 분류값 입력 필요'))
                fields.extend([(c['id']+'_class', c['region']+'의 분류값이 올바른가요?', ['올바름','잘못됨','판단 어려움']), (c['id']+'_scope', c['region']+'은 도구의 검사 범위에 해당하나요?', ['범위 안','범위 밖','판단 어려움'])])
        fields.append(('missed', '표시되지 않은 다른 문제의 위치·이유를 적어 주세요. 없으면 ‘없음’.', None))
        survey('위치별 판단', fields, key)
        st.stop()
    if kind == 'internal':
        st.success('팀 내부 평가를 마쳤습니다.')
        st.stop()
    if 'e3_ready' not in rec:
        st.info('이제 슬라이드의 내용을 이해하는 평가를 진행합니다. 질문은 한 번에 하나씩 표시합니다. 처음 질문은 슬라이드 읽는 시간도 포함합니다. 여러 페이지인 자료는 이전·다음 페이지 버튼으로 전체 자료를 볼 수 있으며, 페이지를 넘기는 시간도 풀이시간에 포함됩니다.')
        if st.button('내용 이해 평가 시작'):
            put('e3_ready', {'at':time.time()})
        st.stop()
    if 'practice' not in rec:
        st.subheader('연습 문항 · 분석에서 제외')
        practice = core.load('practice.json')
        q = practice['questions'][0]
        p = core.asset(practice['after'])
        src = 'data:image/png;base64,'+base64.b64encode(p.read_bytes()).decode()
        result = timer(data={'identity':token+'-practice','image':src,'stem':q['stem'],'options':q['options']},key=token+'-practice',on_response_change=lambda: None)
        if result.response:
            try:
                event=core.check_timing(dict(result.response),q)
                put('practice',event)
            except ValueError as e:
                st.error(str(e))
        st.stop()
    for i, (slide, variant) in enumerate(core.sequence(m, arm)):
        qs = list(enumerate(slide['questions']))
        if arm.endswith('2'):
            qs.reverse()
        for position, (qi, q) in enumerate(qs):
            key = 'e3:'+slide['id']+':'+str(qi)
            if key in rec:
                continue
            st.subheader(f'내용 이해 평가 · 자료 {i+1} · 질문 {position+1}/{len(qs)}')
            sources = images_for(slide,variant)
            identity = token+'-'+m.get('revision','v1')+'-'+key
            result = timer(data={'identity':identity,'images':sources,'stem':q['stem'],'options':q['options']}, key=identity, on_response_change=lambda: None)
            if result.response:
                event = dict(result.response)
                try:
                    core.check_timing(event, q)
                    if event.get('page_count')!=len(sources):
                        raise ValueError('자료 페이지 수 기록이 올바르지 않습니다.')
                    if event['identity'] != identity:
                        raise ValueError('문항 식별 정보 불일치')
                    event.update({'base_id':slide['id'],'variant':variant,'question_id':q['id'],'question_position':position+1,'manifest_revision':m.get('revision','v1'),'correct':event['answer']==q['answer'] if 'answer' in q else None})
                    put(key, event)
                except ValueError as e:
                    st.error(str(e))
            st.stop()
        key = 'rating:'+slide['id']
        if key not in rec:
            survey('읽기 쉬운 정도', [('rating','이 자료는 얼마나 읽기 쉬웠나요?',RATE)], key)
            st.stop()
    st.success('실험 1과 3의 답변을 모두 저장했습니다.' if not demo else '체험을 마쳤습니다. 연구 응답은 저장하지 않았습니다.')
    if demo:
        st.subheader('문항별 측정시간 확인 · 체험용')
        st.caption('연습 문항과 5점 평정 시간은 제외했습니다. 이 표는 연구 응답으로 저장되지 않습니다.')
        st.table([{'자료':v['base_id'], '질문':v['question_id'], '풀이시간(초)':round(v['elapsed_ms']/1000,3), '탭 이탈(초)':round(v['hidden_ms']/1000,3)} for k,v in rec.items() if k.startswith('e3:')])

elif kind == 'editor':
    group = arm if arm in ['A','B'] else 'A'
    st.write('PowerPoint로 수정합니다.' if group=='A' else 'PowerPoint와 SlideGuard를 함께 사용합니다.')
    st.write('같은 원본 PPT 전체를 최대 '+str(m['e2']['limit_seconds']//60)+'분 동안 수정합니다. 수치·내용은 보존하고 글자·색·배치를 고쳐 주세요.')
    baseline = core.asset_bytes(m['e2']['baseline'],m)
    st.download_button('원본 전체 PPTX 내려받기',baseline,file_name='HousePrice_original.pptx')
    if 'e2_pre' not in rec:
        survey('연습 후 사전 설문', [('confidence','PowerPoint 수정 작업 자신감',['1 전혀 자신 없음','2 자신 없는 편','3 보통','4 자신 있는 편','5 매우 자신 있음'])], 'e2_pre')
    elif 'e2_start' not in rec:
        st.write('원본과 도구를 열고 연습을 마쳤다면 시작하세요. 시작 이후 작업시간을 기록합니다.')
        if st.button('준비 완료 · 작업 시작'):
            put('e2_start', {'server_time':time.time()})
    elif 'e2_stop' not in rec:
        st.info('작업 중입니다. PowerPoint에서 수정을 마치고 저장한 직후 종료 버튼을 누르세요. 제한 시간이 되면 운영자가 작업을 중지시킵니다.')
        reason=st.radio('종료 상태',['스스로 완료','제한 시간 도달','기술적 중단'])
        if st.button('수정 중지 · 종료 기록'):
            elapsed=time.time()-rec['e2_start']['server_time']
            put('e2_stop', {'server_time':time.time(),'elapsed_seconds':elapsed,'reason':reason,'over_limit':elapsed>m['e2']['limit_seconds']})
    elif 'e2_post' not in rec:
        st.caption('파일 업로드와 사후 설문 시간은 수정 작업시간에 포함하지 않습니다.')
        with st.form('e2_post'):
            upload=st.file_uploader('수정한 PPTX · 최대 20MB',type=['pptx'],max_upload_size=20)
            changes=st.text_area('원본 장 번호·위치 / 문제라고 생각한 이유 / 어떻게 수정했는지')
            missed=st.text_area('발견했지만 수정하지 못한 부분(없으면 없음)')
            effort=question('작업에 든 노력',['1 매우 적음','2 적음','3 보통','4 큼','5 매우 큼'],'effort')
            satisfaction=question('결과물 만족도',['1 매우 불만족','2 불만족','3 보통','4 만족','5 매우 만족'],'satisfaction')
            if st.form_submit_button('결과물과 사후 설문 제출'):
                if upload and changes and missed and effort and satisfaction:
                    try:
                        file={'file_id':'demo-not-stored'} if demo else core.upload(token,upload.getvalue())
                        put('e2_post', {'output_file':file['file_id'],'output_sha256':file.get('sha256'),'changes':changes,'unfixed':missed,'effort':effort,'satisfaction':satisfaction})
                    except (ValueError,RuntimeError) as error:
                        st.error(str(error))
                else:
                    st.error('결과물과 각 항목을 확인해 주세요.')
    else:
        st.success('결과물과 사후 설문 제출을 마쳤습니다.')
elif kind == 'reviewer':
    st.write('운영자가 배부한 원본과 익명 결과물을 PowerPoint에서 열어 비교하세요. 원본 전체를 확인하고, 수정하지 않은 위치의 문제도 평가해 주세요. 결과물 하나에 여러 위치를 반복 기록할 수 있습니다.')
    n=sum(k.startswith('review:') for k in rec)
    fields=[('output','익명 결과물 코드',None),('slide','원본 장 번호 / 결과물 장 번호',None),('location','문제 위치와 유형',None),('found','참가자가 이 위치를 문제로 삼아 수정했나요?',['수정함','수정하지 않음','판단 어려움']),('original','수정 전 실제 문제인가요?',['있음','없음','판단 어려움']),('state','수정 후 상태',['완전 해결','일부 개선','변화 없음','악화','판단 어려움']),('direction','수정 방향',['타당','부적절','판단 어려움']),('description','어떻게 바뀌었나요? 수정하지 않았으면 남은 문제를 적어 주세요.',None),('loss','정보 손실이나 새 문제',['없음','있음','판단 어려움']),('readability','읽기 쉬운 정도',RATE)]
    st.caption(f'현재 {n}개 위치를 기록했습니다. 전체 평정은 같은 장에서 한 번만 기록하고, 나머지 위치에서는 아래 위치 판단을 근거로 운영자가 중복을 제외합니다.')
    survey('익명 결과물의 위치별 평가',fields,'review:'+str(n))
    st.info('같은 익명 결과물 코드로 다른 위치를 추가 기록하거나, 평가를 마쳤으면 창을 닫아도 됩니다.')
