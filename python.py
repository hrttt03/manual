import streamlit as  st
import io
from openpyxl import Workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
from PIL import Image as PilImage
from openpyxl.styles import Alignment

st.title("マニュアル作成ツール")

if 'steps' not in st.session_state:
    st.session_state['steps'] = []
    
st.subheader("新規手順の追加")

uploaded_file = st.file_uploader("画像を選んでください", type=['png','jpg','jpeg'], key = "uploader")
description = st.text_area("説明を入力してください", height=80, key="desc")

if st.button("この手順を追加する"):
    if uploaded_file is not None and description:
        
        img_data = uploaded_file.getvalue()
        
        step_data = {
            "image": img_data,
            "text": description
        }
        st.session_state['steps'].append(step_data)
        st.success("手順を追加しました!次の手順があれば入力してください。")
    else:
        st.error("画像と説明の両方を入力してください。")
        
st.write('---')
st.subheader(f"作成中の手順(合計:{len(st.session_state['steps'])}件)")

for i, step in enumerate(st.session_state['steps']):
    with st.expander(f"手順{i+1}:{step['text'][:20]}..."):
        st.write(step['text'])
        st.image(step['image'],width=200)
        
        
if len(st.session_state['steps']) > 0:
    st.write("---")
    if st.button("全手順をExcelに出力"):
        
        #Excel作成開始
        wb = Workbook()
        ws = wb.active
        ws.title = "操作マニュアル"
        
        ws["A1"] = "No."
        ws["B1"] = "説明"
        ws["C1"] = "画像"
        
        ws.column_dimensions['B'].width = 40
        ws.column_dimensions['C'].width = 10
        
        current_row = 2
        for i, step in enumerate(st.session_state['steps']):
            
            ws.cell(row=current_row, column=1, value=i+1).alignment = Alignment(vertical="top")
            ws.cell(row=current_row, column=2, value=step['text']).alignment = Alignment(vertical="top")
            
            pil_img = PilImage.open(io.BytesIO(step['image']))
            pil_img.thumbnail((300,300))
            
            img_stream = io.BytesIO()
            pil_img.save(img_stream, format='PNG')
            img_stream.seek(0)
            
            xl_img = OpenpyxlImage(img_stream)
            
            xl_img.anchor = f'C{current_row}'
            ws.add_image(xl_img)
            
            ws.row_dimensions[current_row].height = 230
            
            current_row += 1
            
        
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        st.download_button(
            label="完成したマニュアルをダウンロード",
            data=output,
            file_name="manual_complate.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    
    