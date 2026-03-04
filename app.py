import streamlit as st
import csv
from io import BytesIO, StringIO
from openpyxl import Workbook, load_workbook

st.title("📂 Excel/CSV 互转工具")
st.write("上传 CSV 变 XLSX，上传 XLSX 变 CSV")

# 文件上传
uploaded_file = st.file_uploader("选择一个文件", type=["csv", "xlsx"])

if uploaded_file is not None:
    file_name = uploaded_file.name
    
    # 1. CSV 转 XLSX
    if file_name.endswith('.csv'):
        # 读取上传的 CSV
        stringio = StringIO(uploaded_file.getvalue().decode("utf-8-sig"))
        csv_reader = csv.reader(stringio)
        
        # 创建 Excel 对象
        wb = Workbook()
        ws = wb.active
        for row in csv_reader:
            ws.append(row)
            
        # 保存到内存
        output = BytesIO()
        wb.save(output)
        
        st.success("转换完成！")
        st.download_button(
            label="点击下载 XLSX 文件",
            data=output.getvalue(),
            file_name=file_name.replace(".csv", ".xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    # 2. XLSX 转 CSV
    elif file_name.endswith('.xlsx'):
        wb = load_workbook(uploaded_file)
        ws = wb.active
        
        # 写入内存字符串
        output = StringIO()
        csv_writer = csv.writer(output)
        for row in ws.iter_rows(values_only=True):
            csv_writer.writerow(row)
            
        st.success("转换完成！")
        st.download_button(
            label="点击下载 CSV 文件",
            data=output.getvalue().encode('utf-8-sig'),
            file_name=file_name.replace(".xlsx", ".csv"),
            mime="text/csv"
        )