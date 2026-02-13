import streamlit as st
import pandas as pd
import openpyxl
import io
import zipfile

st.set_page_config(page_title="Excel 自动填充工具", layout="centered")
st.title("📂 ICS2 数据自动填充工具")

# 文件上传
source_file = st.file_uploader("1. 上传 containerinformation (源文件)", type=["xlsx"])
template_file = st.file_uploader("2. 上传 icstemplate (模板文件)", type=["xlsx"])

if source_file and template_file:
    if st.button("🚀 开始处理"):
        try:
            # 1. 读取并预处理数据
            df = pd.read_excel(source_file)
            
            # 清洗列名：去除空格、转换为字符串
            df.columns = [str(c).strip() for c in df.columns]
            
            # 检查必要列
            required_cols = ['单号', '件数', '重量(KGS)', 'HS CODE', '品名']
            missing = [c for c in required_cols if c not in df.columns]
            if missing:
                st.error(f"❌ 缺少必要列: {missing}")
                st.stop()

            # 填充单号空行
            df['单号'] = df['单号'].ffill()

            # 2. 内存处理 ZIP
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "a", zipfile.ZIP_DEFLATED, False) as zip_file:
                # 按原始顺序分组
                grouped = df.groupby('单号', sort=False)
                
                progress_bar = st.progress(0)
                status_text = st.empty()
                
                for idx, (bill_no, group) in enumerate(grouped):
                    status_text.text(f"正在处理第 {idx+1}/{len(grouped)} 个单号: {bill_no}")
                    
                    # 重新载入模板
                    template_file.seek(0)
                    wb = openpyxl.load_workbook(template_file)
                    ws = wb.active
                    
                    # 记录 F130 原始值
                    f130_val = ws['F130'].value

                    # 填充 B5, B8, B9
                    ws['B5'] = bill_no
                    ws['B8'] = group['件数'].sum()
                    ws['B9'] = group['重量(KGS)'].sum()

                    # 循环填充 130 行起的明细
                    for i, (_, row) in enumerate(group.iterrows()):
                        r = 130 + i
                        ws[f'A{r}'] = row['HS CODE']
                        ws[f'B{r}'] = row['品名']
                        ws[f'C{r}'] = row['件数']
                        ws[f'D{r}'] = "PK-Package"
                        ws[f'E{r}'] = row['重量(KGS)']
                        ws[f'F{r}'] = f130_val

                    # 保存到 ZIP
                    excel_out = io.BytesIO()
                    wb.save(excel_out)
                    clean_name = "".join([c for c in str(bill_no) if c.isalnum() or c in (' ', '.', '_')]).strip()
                    zip_file.writestr(f"{clean_name}.xlsx", excel_out.getvalue())
                    
                    progress_bar.progress((idx + 1) / len(grouped))

            status_text.text("✅ 处理成功！请点击下方按钮下载。")
            st.download_button(
                label="📥 下载所有结果 (ZIP)",
                data=zip_buffer.getvalue(),
                file_name="Output_Files.zip",
                mime="application/zip"
            )

        except Exception as e:
            st.error(f"⚠️ 处理出错: {str(e)}")
else:

    st.info("💡 请在上方上传两个 Excel 文件后开始。")
