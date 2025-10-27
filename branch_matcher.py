import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill
from io import BytesIO

# Keywords
head_office_keywords = ['Head Office', 'Main Office', 'Central Office']
department_keywords = ['CAD', 'RCAD', 'RHQ', 'Credit Admin']

def contains_any(text, keywords):
    if pd.isna(text):
        return False
    return any(k.lower() in str(text).lower() for k in keywords)

def extract_city_address(text, db):
    text_lower = str(text).lower()
    for branch in db['Bank Branch']:
        branch_lower = str(branch).lower()
        for word in branch_lower.split():
            if word in text_lower:
                parts = branch_lower.split()
                if len(parts) >= 2:
                    city = parts[-1].title()
                    address = ' '.join(parts[:-1]).title()
                    return city, address
                else:
                    return parts[0].title(), ''
    return '', ''

def match_branch(row, db):
    text = str(row.get('Bank Branch', '')).strip()
    
    city_col = row.get('City', '')
    address_col = row.get('Address', '')
    
    if not city_col or not address_col:
        city, address = extract_city_address(text, db)
    else:
        city, address = str(city_col).strip(), str(address_col).strip()

    # 1️⃣ Head Office
    if contains_any(text, head_office_keywords):
        match = db[db['Bank Branch'].str.contains('|'.join(head_office_keywords), case=False, na=False)]
        if not match.empty:
            return match.iloc[0]['Branch Code'], match.iloc[0]['Bank Branch']

    # 2️⃣ City + Address
    if city and address:
        match = db[db['Bank Branch'].str.contains(city, case=False, na=False) &
                   db['Bank Branch'].str.contains(address, case=False, na=False)]
        if not match.empty:
            return match.iloc[0]['Branch Code'], match.iloc[0]['Bank Branch']

    # 3️⃣ Department
    if contains_any(text, department_keywords):
        match = db[db['Bank Branch'].str.contains('|'.join(department_keywords), case=False, na=False)]
        if not match.empty:
            return match.iloc[0]['Branch Code'], match.iloc[0]['Bank Branch']

    # 4️⃣ Address only
    if address:
        match = db[db['Bank Branch'].str.contains(address, case=False, na=False)]
        if not match.empty:
            return match.iloc[0]['Branch Code'], match.iloc[0]['Bank Branch']

    # 5️⃣ Only city exists
    if city and not address and not contains_any(text, head_office_keywords + department_keywords):
        match = db[db['Bank Branch'].str.contains(city, case=False, na=False)]
        if not match.empty:
            return match.iloc[0]['Branch Code'], match.iloc[0]['Bank Branch']

    # 6️⃣ No match
    return '', ''

def highlight_blanks(df_bytes):
    wb = openpyxl.load_workbook(BytesIO(df_bytes))
    ws = wb.active
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        if not row[1].value or not row[3].value:
            for cell in row:
                cell.fill = yellow_fill
    output_stream = BytesIO()
    wb.save(output_stream)
    return output_stream

# Streamlit App
st.set_page_config(page_title="Smart Branch Code Matcher v2", layout="wide")
st.title("🏦 Smart Branch Code Matcher v2")

st.markdown("""
Upload your **Target Excel** and the **BankBranches.xlsx**. The app will automatically fill **Branch Code** and **Latest Branch**.
Unmatched rows are highlighted in **yellow**.
""")

target_file = st.file_uploader("Upload Target Excel", type=["xlsx"])
db_file = st.file_uploader("Upload BankBranches.xlsx", type=["xlsx"])

if target_file and db_file:
    target_df = pd.read_excel(target_file)
    db_df = pd.read_excel(db_file)

    # Apply matching
    target_df[['Branch Code', 'Latest Branch']] = target_df.apply(
        lambda row: pd.Series(match_branch(row, db_df)), axis=1
    )

    # Save to Excel in memory
    output_stream = BytesIO()
    target_df.to_excel(output_stream, index=False)
    highlighted_stream = highlight_blanks(output_stream.getvalue())

    st.success("✅ Matching completed!")

    st.download_button(
        label="Download Result.xlsx",
        data=highlighted_stream.getvalue(),
        file_name="Result.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    st.dataframe(target_df)
