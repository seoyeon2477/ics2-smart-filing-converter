from pathlib import Path
import streamlit as st
import pandas as pd
from converter import extract,export,HEADERS
st.set_page_config(page_title='ICS2 Smart Filing Converter',layout='wide')
st.title('ICS2 Smart Filing Converter v1.2')
st.caption('HOUSE BL → HSCODE Upload | 신고 전 검토용')
st.caption('기본 HSCODE Upload 양식 내장 · 별도 업로드 불필요')
with st.expander('사용자 지정 엑셀 양식 (선택)'):
    custom=st.file_uploader('변경된 빈 HSCODE Upload 양식',type=['xlsx'])
template=custom.getvalue() if custom is not None else (Path(__file__).resolve().parent / 'HSCODE_Template.xlsx').read_bytes()
files=st.file_uploader('HOUSE BL PDF',type=['pdf'],accept_multiple_files=True)
if template and files:
    rows=[]; failed=False; seen=set()
    for f in files:
        try:
            rr,ww=extract(f.getvalue()); keys={(r[8],r[1]) for r in rr}
            if seen & keys: raise ValueError('중복 HBL / 컨테이너')
            seen.update(keys); rows.extend(rr)
            for w in ww: st.warning(f'{f.name}: {w}')
        except Exception as e: st.error(f'{f.name}: {e}'); failed=True
    if rows:
        edited=st.data_editor(pd.DataFrame(rows,columns=HEADERS),hide_index=True,num_rows='fixed')
        st.warning('복수 HS CODE별 행의 수치가 반복됩니다. 실제 적입 내역과 중복 집계 여부를 확인하세요.')
        if st.checkbox('실제 HS CODE별 적입 내역 및 수량·중량·용적을 검토했습니다.') and not failed:
            try: st.download_button('엑셀 다운로드',export(template,edited.fillna('').values.tolist()),'HSCODE_Upload.xlsx')
            except Exception as e: st.error(str(e))

# Always-visible conversion rule footer
st.divider()
st.info("PACKAGES → GT 자동 변환")

st.warning("복수 HS CODE의 경우 코드별로 개별 행을 생성하며, 동일 컨테이너의 QTY, GWT, CBM은 모든 행에 동일한 수치로 입력됩니다. 실제 HS CODE별 적입 내역 및 수량·중량·용적과 상이하거나 중복 집계될 수 있으므로, 시스템 업로드 및 ICS2 신고 전 반드시 재검토 바랍니다.")
