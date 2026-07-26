import streamlit as st
import pandas as pd
import io
import zipfile
import re
import os

from datetime import datetime
from pypdf import PdfReader, PdfWriter


# ============================================================
# PAGE CONFIG
# ============================================================

st.set_page_config(
    page_title="PDF Compiler",
    page_icon="↻",
    layout="wide"
)


# ============================================================
# CUSTOMER MAPPING
# ============================================================

CUSTOMER_MAPPING = {
    "ecart": "Lazada",
    "global digital niaga": "Blibli",
    "sinergi sukses mobilindo": "Akulaku",
}


# ============================================================
# SESSION STATE
# ============================================================

DEFAULT_STATE = {
    "mode": "Compile Invoice + Faktur Pajak + PO",
    "excel_data": None,
    "pdf_files": None,
    "results": None,
    "compiled_files": None,
    "merge_results": None,
    "merge_compiled_files": None,
    "excel_uploader_version": 0,
    "pdf_uploader_version": 0,
    "merge_excel_uploader_version": 0,
    "merge_pdf_uploader_version": 0,
    "merge_excel_data": None,
    "merge_pdf_files": None,
    "merge_invoice_column": None,
    "merge_tax_column": None,
}

for key, value in DEFAULT_STATE.items():
    if key not in st.session_state:
        st.session_state[key] = value


# ============================================================
# HELPER: NORMALIZE TEXT
# ============================================================

def normalize_text(value):

    if value is None:
        return ""

    if pd.isna(value):
        return ""

    return str(value).strip().lower()


# ============================================================
# HELPER: CLEAN IDENTIFIER
# ============================================================

def clean_identifier(value):

    text = normalize_text(value)

    text = re.sub(
        r"[^a-z0-9]",
        "",
        text
    )

    return text


# ============================================================
# HELPER: SAFE FILENAME
# ============================================================

def safe_filename(filename):

    filename = str(filename)

    filename = re.sub(
        r'[<>:"/\\|?*]',
        "_",
        filename
    )

    return filename


# ============================================================
# HELPER: DETECT COLUMN
# ============================================================

def detect_column(columns, keywords):

    normalized_columns = {}

    for column in columns:

        normalized_columns[column] = normalize_text(
            column
        )

    # Exact match

    for keyword in keywords:

        keyword_normalized = normalize_text(
            keyword
        )

        for original_column, normalized_column in normalized_columns.items():

            if normalized_column == keyword_normalized:

                return original_column

    # Partial match

    for keyword in keywords:

        keyword_normalized = normalize_text(
            keyword
        )

        for original_column, normalized_column in normalized_columns.items():

            if keyword_normalized in normalized_column:

                return original_column

    return None


# ============================================================
# HELPER: DETECT CUSTOMER
# ============================================================

def detect_customer_from_excel(customer_name):

    customer_text = normalize_text(
        customer_name
    )

    for keyword, mapped_name in CUSTOMER_MAPPING.items():

        if keyword in customer_text:

            return mapped_name

    # Kalau tidak ada mapping,
    # gunakan nama customer dari Excel

    if customer_text:

        return str(customer_name).strip()

    return "Unknown Customer"


# ============================================================
# HELPER: FIND MATCHING PDF
# ============================================================

def find_matching_pdf(identifier, pdf_files):

    identifier_clean = clean_identifier(
        identifier
    )

    if not identifier_clean:

        return []

    matched_files = []

    for pdf in pdf_files:

        filename_clean = clean_identifier(
            pdf.name
        )

        if identifier_clean in filename_clean:

            matched_files.append(
                pdf
            )

    return matched_files


# ============================================================
# HELPER: FIND PO
# ============================================================

def find_po_by_so(so_number, pdf_files):

    return find_matching_pdf(
        so_number,
        pdf_files
    )


# ============================================================
# HELPER: PARSE DATE
# ============================================================

def parse_date_from_text(text):

    text = str(text)

    # DDMMYYYY

    match = re.search(
        r"(?<!\d)(\d{2})(\d{2})(\d{4})(?!\d)",
        text
    )

    if match:

        day = match.group(1)
        month = match.group(2)
        year = match.group(3)

        try:

            return datetime.strptime(
                f"{day}{month}{year}",
                "%d%m%Y"
            )

        except ValueError:

            pass

    # YYYYMMDD

    match = re.search(
        r"(?<!\d)(\d{4})(\d{2})(\d{2})(?!\d)",
        text
    )

    if match:

        year = match.group(1)
        month = match.group(2)
        day = match.group(3)

        try:

            return datetime.strptime(
                f"{year}{month}{day}",
                "%Y%m%d"
            )

        except ValueError:

            pass

    # Date dengan separator

    patterns = [

        (
            r"(?<!\d)\d{1,2}-\d{1,2}-\d{4}(?!\d)",
            "%d-%m-%Y"
        ),

        (
            r"(?<!\d)\d{1,2}\.\d{1,2}\.\d{4}(?!\d)",
            "%d.%m.%Y"
        ),

        (
            r"(?<!\d)\d{1,2}/\d{1,2}/\d{4}(?!\d)",
            "%d/%m/%Y"
        ),

        (
            r"(?<!\d)\d{4}-\d{1,2}-\d{1,2}(?!\d)",
            "%Y-%m-%d"
        ),

        (
            r"(?<!\d)\d{4}\.\d{1,2}\.\d{1,2}(?!\d)",
            "%Y.%m.%d"
        ),

        (
            r"(?<!\d)\d{4}/\d{1,2}/\d{1,2}(?!\d)",
            "%Y/%m/%d"
        ),

    ]

    for regex, date_format in patterns:

        match = re.search(
            regex,
            text
        )

        if match:

            date_text = match.group(0)

            try:

                return datetime.strptime(
                    date_text,
                    date_format
                )

            except ValueError:

                pass

    # Month name

    month_names = (
        "January|February|March|April|May|June|"
        "July|August|September|October|November|December"
    )

    regex = (
        rf"(\d{{1,2}})\s+"
        rf"({month_names})\s+"
        rf"(\d{{4}})"
    )

    match = re.search(
        regex,
        text,
        re.IGNORECASE
    )

    if match:

        date_text = match.group(0)

        try:

            return datetime.strptime(
                date_text,
                "%d %B %Y"
            )

        except ValueError:

            pass

    return None


# ============================================================
# HELPER: FORMAT DATE
# ============================================================

def format_date_for_filename(date_value):

    if date_value is None:

        return "Unknown Date"

    if os.name == "nt":

        return date_value.strftime(
            "%#d %B %Y"
        )

    return date_value.strftime(
        "%-d %B %Y"
    )


# ============================================================
# HELPER: EXTRACT PO DATE
# ============================================================

def extract_po_date(po_filename):

    filename_without_extension = re.sub(
        r"\.pdf$",
        "",
        po_filename,
        flags=re.IGNORECASE
    )

    date_value = parse_date_from_text(
        filename_without_extension
    )

    if date_value is None:

        return "Unknown Date"

    return format_date_for_filename(
        date_value
    )


# ============================================================
# HELPER: MERGE PDF
# ============================================================

def merge_pdf_files(pdf_files):

    writer = PdfWriter()

    for pdf in pdf_files:

        try:

            pdf.seek(0)

            reader = PdfReader(
                pdf
            )

            for page in reader.pages:

                writer.add_page(
                    page
                )

        except Exception as e:

            st.warning(
                f"Gagal membaca file "
                f"{pdf.name}: {e}"
            )

    output = io.BytesIO()

    writer.write(
        output
    )

    output.seek(0)

    return output


# ============================================================
# HELPER: CLASSIFY MERGE PDF
# ============================================================

def classify_merge_pdf(pdf):

    filename = os.path.basename(
        pdf.name
    )

    filename_lower = filename.lower()

    filename_without_extension = re.sub(
        r"\.pdf$",
        "",
        filename_lower,
        flags=re.IGNORECASE
    )

    # Hapus prefix internal kalau ada

    filename_without_extension = re.sub(
        r"^01_",
        "",
        filename_without_extension
    )

    filename_without_extension = re.sub(
        r"^02_",
        "",
        filename_without_extension
    )

    # Invoice:
    # ID2*
    # 126*

    if filename_without_extension.startswith(
        "id2"
    ):

        return "Invoice"

    if filename_without_extension.startswith(
        "126"
    ):

        return "Invoice"

    # Faktur Pajak:
    # 04*
    # outputtaxinvoice*

    if filename_without_extension.startswith(
        "04"
    ):

        return "Faktur Pajak"

    if filename_without_extension.startswith(
        "outputtaxinvoice"
    ):

        return "Faktur Pajak"

    return "Unknown"


# ============================================================
# HELPER: FIND MERGE INVOICE
# ============================================================

def find_merge_invoice(
    invoice_number,
    pdf_files
):

    identifier = clean_identifier(
        invoice_number
    )

    matches = []

    if not identifier:

        return matches

    for pdf in pdf_files:

        document_type = classify_merge_pdf(
            pdf
        )

        if document_type != "Invoice":

            continue

        filename_clean = clean_identifier(
            pdf.name
        )

        # Cari berdasarkan nomor invoice

        if identifier in filename_clean:

            matches.append(
                pdf
            )

    return matches


# ============================================================
# HELPER: FIND MERGE TAX
# ============================================================

def find_merge_tax(
    tax_number,
    pdf_files
):

    identifier = clean_identifier(
        tax_number
    )

    matches = []

    if not identifier:

        return matches

    for pdf in pdf_files:

        document_type = classify_merge_pdf(
            pdf
        )

        if document_type != "Faktur Pajak":

            continue

        filename_clean = clean_identifier(
            pdf.name
        )

        # Cari berdasarkan nomor faktur pajak

        if identifier in filename_clean:

            matches.append(
                pdf
            )

    return matches


# ============================================================
# RESET COMPILE EXCEL
# ============================================================

def reset_excel():

    st.session_state.excel_data = None

    st.session_state.results = None

    st.session_state.compiled_files = None

    st.session_state.excel_uploader_version += 1


# ============================================================
# RESET COMPILE PDF
# ============================================================

def reset_pdf():

    st.session_state.pdf_files = None

    st.session_state.results = None

    st.session_state.compiled_files = None

    st.session_state.pdf_uploader_version += 1


# ============================================================
# RESET MERGE EXCEL
# ============================================================

def reset_merge_excel():

    st.session_state.merge_results = None

    st.session_state.merge_compiled_files = None
    st.session_state.merge_excel_data = None
    st.session_state.merge_invoice_column = None
    st.session_state.merge_tax_column = None

    st.session_state.merge_excel_uploader_version += 1


# ============================================================
# RESET MERGE PDF
# ============================================================

def reset_merge_pdf():

    st.session_state.merge_results = None

    st.session_state.merge_compiled_files = None
    st.session_state.merge_pdf_files = None

    st.session_state.merge_pdf_uploader_version += 1


# ============================================================
# TITLE
# ============================================================

st.title(
    "PDF Compiler"
)


# ============================================================
# MODE SELECTOR
# ============================================================



selected_mode = st.radio(

    "Mode",

    [
        "Compile Invoice + Faktur Pajak + PO",
        "Merge Invoice + Faktur Pajak"
    ],

    horizontal=True,

    key="selected_mode"
)


# ============================================================
# MODE 1
# COMPILE INVOICE + FAKTUR PAJAK + PO
# ============================================================

if selected_mode == "Compile Invoice + Faktur Pajak + PO":

    st.write(
        "Upload Excel dan semua file PDF. "
        "Sistem akan mencocokkan Invoice, Faktur Pajak, "
        "dan PO secara otomatis berdasarkan data Excel."
    )


    # ========================================================
    # STEP 1: UPLOAD EXCEL
    # ========================================================

    st.divider()

    st.header(
        "1. Upload Excel"
    )


    col_excel_upload, col_excel_restart = st.columns(
        [10, 1]
    )


    with col_excel_upload:

        excel_file = st.file_uploader(

            "Pilih file Excel",

            type=[
                "xlsx",
                "xls"
            ],

            key=(
                "excel_upload_"
                + str(
                    st.session_state.excel_uploader_version
                )
            )

        )


    with col_excel_restart:

        st.write("")

        st.write("")

        if st.button(

            "↻",

            key="restart_excel_button",

            help="Hapus file Excel dan mulai ulang"

        ):

            reset_excel()

            st.rerun()


    # ========================================================
    # PROCESS EXCEL
    # ========================================================

    if excel_file is not None:

        try:

            df = pd.read_excel(
                excel_file
            )

            st.session_state.excel_data = df


            st.success(

                f"Excel berhasil dibaca. "
                f"Ditemukan {len(df)} baris data."

            )


            with st.expander(
                "Lihat data Excel"
            ):

                st.dataframe(

                    df,

                    use_container_width=True,

                    hide_index=True

                )


            columns = list(
                df.columns
            )


            # =================================================
            # DETECT COLUMNS
            # =================================================

            customer_column = detect_column(

                columns,

                [
                    "Customer Name",
                    "Customer"
                ]

            )


            invoice_column = detect_column(

                columns,

                [
                    "Invoice No.",
                    "Invoice No",
                    "Invoice Number",
                    "Invoice"
                ]

            )


            po_column = detect_column(

                columns,

                [
                    "Customer PO",
                    "PO Number",
                    "PO No.",
                    "PO No",
                    "Purchase Order",
                    "PO"
                ]

            )


            so_column = detect_column(

                columns,

                [
                    "CRM SO",
                    "SO Number",
                    "SO No.",
                    "SO No",
                    "Sales Order",
                    "SO"
                ]

            )


            tax_column = detect_column(

                columns,

                [
                    "Faktur Pajak",
                    "Tax Invoice",
                    "Tax Number",
                    "Faktur"
                ]

            )


            missing_columns = []


            if customer_column is None:

                missing_columns.append(
                    "Customer Name"
                )


            if invoice_column is None:

                missing_columns.append(
                    "Invoice No."
                )


            if po_column is None:

                missing_columns.append(
                    "Customer PO"
                )


            if so_column is None:

                missing_columns.append(
                    "CRM SO"
                )


            if tax_column is None:

                missing_columns.append(
                    "Faktur Pajak"
                )


            if missing_columns:

                st.error(

                    "Kolom berikut tidak ditemukan: "
                    + ", ".join(
                        missing_columns
                    )

                )


                st.write(
                    "Kolom yang tersedia:"
                )


                st.write(
                    columns
                )


            else:

                st.success(
                    "Semua kolom yang diperlukan berhasil dikenali."
                )


                with st.expander(
                    "Lihat kolom yang digunakan"
                ):

                    st.write(
                        f"Customer Name: {customer_column}"
                    )

                    st.write(
                        f"Invoice No.: {invoice_column}"
                    )

                    st.write(
                        f"Customer PO: {po_column}"
                    )

                    st.write(
                        f"CRM SO: {so_column}"
                    )

                    st.write(
                        f"Faktur Pajak: {tax_column}"
                    )


                # =============================================
                # STEP 2: UPLOAD PDF
                # =============================================

                st.divider()

                st.header(
                    "2. Upload Semua PDF"
                )


                col_pdf_upload, col_pdf_restart = st.columns(
                    [10, 1]
                )


                with col_pdf_upload:

                    pdf_files = st.file_uploader(

                        "Pilih semua file PDF",

                        type=[
                            "pdf"
                        ],

                        accept_multiple_files=True,

                        key=(

                            "pdf_upload_"

                            + str(

                                st.session_state.pdf_uploader_version

                            )

                        )

                    )


                with col_pdf_restart:

                    st.write("")

                    st.write("")

                    if st.button(

                        "↻",

                        key="restart_pdf_button",

                        help="Hapus semua PDF dan upload ulang"

                    ):

                        reset_pdf()

                        st.rerun()


                if pdf_files:

                    st.session_state.pdf_files = pdf_files


                    st.success(

                        f"{len(pdf_files)} file PDF berhasil dipilih."

                    )


                    with st.expander(

                        "Lihat file PDF yang dipilih"

                    ):

                        for pdf in pdf_files:

                            st.write(
                                pdf.name
                            )


                    # =========================================
                    # STEP 3: DETECT
                    # =========================================

                    st.divider()

                    st.header(
                        "3. Detect Documents"
                    )


                    if st.button(

                        "Detect Documents",

                        type="primary",

                        key="detect_documents_button"

                    ):

                        results = []

                        progress = st.progress(
                            0
                        )

                        total_rows = len(
                            df
                        )


                        for index, row in df.iterrows():

                            customer_value = row[
                                customer_column
                            ]

                            invoice_value = row[
                                invoice_column
                            ]

                            po_value = row[
                                po_column
                            ]

                            so_value = row[
                                so_column
                            ]

                            tax_value = row[
                                tax_column
                            ]


                            customer_excel = str(

                                customer_value

                            ).strip()


                            customer_name = (

                                detect_customer_from_excel(

                                    customer_excel

                                )

                            )


                            invoice_matches = (

                                find_matching_pdf(

                                    invoice_value,

                                    pdf_files

                                )

                            )


                            tax_matches = (

                                find_matching_pdf(

                                    tax_value,

                                    pdf_files

                                )

                            )


                            po_matches = (

                                find_po_by_so(

                                    so_value,

                                    pdf_files

                                )

                            )


                            po_filename = ""

                            po_date = ""


                            if po_matches:

                                po_filename = (

                                    po_matches[0].name

                                )


                                po_date = (

                                    extract_po_date(

                                        po_filename

                                    )

                                )


                            matched_documents = 0


                            if invoice_matches:

                                matched_documents += 1


                            if tax_matches:

                                matched_documents += 1


                            if po_matches:

                                matched_documents += 1


                            if matched_documents == 3:

                                status = "COMPLETE"

                            elif matched_documents > 0:

                                status = "PARTIAL"

                            else:

                                status = "NOT FOUND"


                            results.append({

                                "Row": index + 1,

                                "Customer Excel":
                                    customer_excel,

                                "Customer":
                                    customer_name,

                                "CRM SO":
                                    so_value,

                                "Invoice No.":
                                    invoice_value,

                                "Customer PO":
                                    po_value,

                                "Faktur Pajak":
                                    tax_value,

                                "Invoice PDF":
                                    invoice_matches,

                                "PO PDF":
                                    po_matches,

                                "Faktur Pajak PDF":
                                    tax_matches,

                                "PO Filename":
                                    po_filename,

                                "PO Date":
                                    po_date,

                                "Matched":
                                    f"{matched_documents}/3",

                                "Status":
                                    status

                            })


                            progress.progress(

                                (
                                    index + 1
                                )
                                / total_rows

                            )


                        st.session_state.results = results

                        st.session_state.compiled_files = None


                        st.success(

                            "Document detection selesai."

                        )


        except Exception as e:

            st.error(

                "Terjadi error saat membaca atau memproses Excel: "
                + str(e)

            )


    # ========================================================
    # STEP 4: MATCHING RESULTS
    # ========================================================

    if st.session_state.results is not None:

        results = st.session_state.results


        st.divider()

        st.header(
            "4. Matching Results"
        )


        complete_count = sum(

            1

            for result in results

            if result["Status"] == "COMPLETE"

        )


        partial_count = sum(

            1

            for result in results

            if result["Status"] == "PARTIAL"

        )


        not_found_count = sum(

            1

            for result in results

            if result["Status"] == "NOT FOUND"

        )


        col1, col2, col3 = st.columns(
            3
        )


        with col1:

            st.metric(
                "Complete",
                complete_count
            )


        with col2:

            st.metric(
                "Partial",
                partial_count
            )


        with col3:

            st.metric(
                "Not Found",
                not_found_count
            )


        display_results = []


        for result in results:

            display_results.append({

                "Row":
                    result["Row"],

                "Customer Excel":
                    result["Customer Excel"],

                "Customer":
                    result["Customer"],

                "CRM SO":
                    result["CRM SO"],

                "Invoice No.":
                    result["Invoice No."],

                "Customer PO":
                    result["Customer PO"],

                "Faktur Pajak":
                    result["Faktur Pajak"],

                "PO File":
                    result["PO Filename"],

                "PO Date":
                    result["PO Date"],

                "Invoice Match":
                    len(
                        result["Invoice PDF"]
                    ),

                "Faktur Pajak Match":
                    len(
                        result["Faktur Pajak PDF"]
                    ),

                "PO Match":
                    len(
                        result["PO PDF"]
                    ),

                "Matched":
                    result["Matched"],

                "Status":
                    result["Status"]

            })


        results_df = pd.DataFrame(
            display_results
        )


        st.dataframe(

            results_df,

            use_container_width=True,

            hide_index=True

        )


        # ====================================================
        # STEP 5: MERGE ORDER
        # ====================================================

        st.divider()

        st.header(
            "5. Merge Order"
        )


        document_options = [

            "Invoice",

            "Faktur Pajak",

            "PO"

        ]


        col1, col2, col3 = st.columns(
            3
        )


        with col1:

            order_1 = st.selectbox(

                "Document 1",

                document_options,

                index=0,

                key="merge_order_1"

            )


        with col2:

            order_2 = st.selectbox(

                "Document 2",

                document_options,

                index=1,

                key="merge_order_2"

            )


        with col3:

            order_3 = st.selectbox(

                "Document 3",

                document_options,

                index=2,

                key="merge_order_3"

            )


        merge_order = [

            order_1,

            order_2,

            order_3

        ]


        if len(

            set(

                merge_order

            )

        ) < 3:

            st.warning(

                "Setiap jenis dokumen hanya boleh dipilih satu kali."

            )


        else:

            st.write(

                "Urutan: "

                + " → ".join(

                    merge_order

                )

            )


            compile_complete_only = st.checkbox(

                "Compile hanya data yang COMPLETE",

                value=True,

                key="compile_complete_only"

            )


            if st.button(

                "Compile PDF",

                type="primary",

                key="compile_pdf_button"

            ):

                compiled_files = []


                progress = st.progress(
                    0
                )


                total_results = len(
                    results
                )


                for result_index, result in enumerate(
                    results
                ):

                    if (

                        compile_complete_only

                        and result["Status"] != "COMPLETE"

                    ):

                        progress.progress(

                            (
                                result_index + 1
                            )
                            / total_results

                        )

                        continue


                    if not result["PO PDF"]:

                        progress.progress(

                            (
                                result_index + 1
                            )
                            / total_results

                        )

                        continue


                    pdfs_to_merge = []


                    for document_type in merge_order:

                        if document_type == "Invoice":

                            matched_files = (

                                result["Invoice PDF"]

                            )

                        elif document_type == "Faktur Pajak":

                            matched_files = (

                                result["Faktur Pajak PDF"]

                            )

                        elif document_type == "PO":

                            matched_files = (

                                result["PO PDF"]

                            )

                        else:

                            matched_files = []


                        for pdf in matched_files:

                            pdfs_to_merge.append(
                                pdf
                            )


                    unique_pdfs = []

                    seen_names = set()


                    for pdf in pdfs_to_merge:

                        if pdf.name not in seen_names:

                            unique_pdfs.append(
                                pdf
                            )

                            seen_names.add(
                                pdf.name
                            )


                    if not unique_pdfs:

                        continue


                    merged_pdf = merge_pdf_files(

                        unique_pdfs

                    )


                    so_number = str(

                        result["CRM SO"]

                    ).strip()


                    customer_name = (

                        result["Customer"]

                    )


                    po_date = (

                        result["PO Date"]

                    )


                    output_name = (

                        f"{so_number}_"

                        f"{customer_name}_"

                        f"{po_date}.pdf"

                    )


                    output_name = safe_filename(

                        output_name

                    )


                    compiled_files.append({

                        "name":
                            output_name,

                        "data":
                            merged_pdf.getvalue()

                    })


                    progress.progress(

                        (
                            result_index + 1
                        )
                        / total_results

                    )


                if compiled_files:

                    st.session_state.compiled_files = (

                        compiled_files

                    )


                    st.success(

                        f"{len(compiled_files)} PDF berhasil di-compile."

                    )

                else:

                    st.session_state.compiled_files = None


                    st.warning(

                        "Tidak ada PDF yang berhasil di-compile."

                    )


    # ========================================================
    # DOWNLOAD MODE 1
    # ========================================================

    if (

        st.session_state.compiled_files is not None

        and len(
            st.session_state.compiled_files
        ) > 0

    ):

        st.divider()

        st.header(
            "6. Download"
        )


        compiled_files = (

            st.session_state.compiled_files

        )


        zip_buffer = io.BytesIO()


        with zipfile.ZipFile(

            zip_buffer,

            "w",

            zipfile.ZIP_DEFLATED

        ) as zip_file:

            for file in compiled_files:

                zip_file.writestr(

                    file["name"],

                    file["data"]

                )


        zip_buffer.seek(0)


        st.download_button(

            label="Download Semua PDF (ZIP)",

            data=zip_buffer,

            file_name="PDF_Compiler_Result.zip",

            mime="application/zip",

            type="primary",

            key="download_all_zip"

        )


        st.subheader(
            "Download Individual PDF"
        )


        for index, file in enumerate(
            compiled_files
        ):

            st.download_button(

                label=file["name"],

                data=file["data"],

                file_name=file["name"],

                mime="application/pdf",

                key=(

                    "download_pdf_"

                    + str(index)

                )

            )

# ============================================================
# MODE 2
# MERGE INVOICE + FAKTUR PAJAK
# ============================================================

else:

    st.header("Merge Invoice + Faktur Pajak")

    st.write(
        "Upload Excel yang berisi Invoice No. dan Faktur Pajak, "
        "lalu upload semua file PDF Invoice dan Faktur Pajak. "
        "Sistem akan mencocokkan keduanya dan menggabungkannya menjadi satu PDF per baris Excel."
    )

    # --------------------------------------------------------
    # EXCEL
    # --------------------------------------------------------

    st.subheader("1. Upload Excel")

    excel_col_1, excel_col_2 = st.columns([8, 1])

    with excel_col_1:

        merge_excel_file = st.file_uploader(
            "Pilih file Excel",
            type=["xlsx", "xls"],
            key=f"merge_excel_uploader_{st.session_state.merge_excel_uploader_version}"
        )

    with excel_col_2:

        st.write("")
        st.write("")

        st.button(
            "↻",
            key="restart_merge_excel_button",
            help="Reset upload Excel",
            on_click=reset_merge_excel
        )

    if merge_excel_file is not None:

        try:

            merge_df = pd.read_excel(
                merge_excel_file
            )

            invoice_column = detect_column(
                merge_df.columns,
                [
                    "Invoice No.",
                    "Invoice No",
                    "Invoice Number",
                    "Invoice"
                ]
            )

            tax_column = detect_column(
                merge_df.columns,
                [
                    "Faktur Pajak",
                    "Faktur Pajak No.",
                    "Faktur Pajak Number",
                    "Tax Invoice",
                    "Tax Invoice No."
                ]
            )

            if invoice_column is None or tax_column is None:

                st.error(
                    "Kolom Invoice No. dan/atau Faktur Pajak tidak ditemukan. "
                    "Pastikan Excel memiliki kolom Invoice No. dan Faktur Pajak."
                )

                st.info(
                    "Kolom yang terbaca: "
                    + ", ".join(
                        [str(column) for column in merge_df.columns]
                    )
                )

                st.session_state.merge_results = None

            else:

                st.success(
                    f"Kolom Invoice: {invoice_column} | "
                    f"Kolom Faktur Pajak: {tax_column}"
                )

                st.dataframe(
                    merge_df[
                        [
                            invoice_column,
                            tax_column
                        ]
                    ],
                    use_container_width=True
                )

                st.session_state.merge_excel_data = merge_df
                st.session_state.merge_invoice_column = invoice_column
                st.session_state.merge_tax_column = tax_column

        except Exception as e:

            st.error(
                f"Gagal membaca file Excel: {e}"
            )

    # --------------------------------------------------------
    # PDF
    # --------------------------------------------------------

    st.subheader("2. Upload Invoice dan Faktur Pajak")

    pdf_col_1, pdf_col_2 = st.columns([8, 1])

    with pdf_col_1:

        merge_pdf_uploads = st.file_uploader(
            "Pilih semua file Invoice dan Faktur Pajak",
            type=["pdf"],
            accept_multiple_files=True,
            key=f"merge_pdf_uploader_{st.session_state.merge_pdf_uploader_version}"
        )

    with pdf_col_2:

        st.write("")
        st.write("")

        st.button(
            "↻",
            key="restart_merge_pdf_button",
            help="Reset upload PDF",
            on_click=reset_merge_pdf
        )

    if merge_pdf_uploads:

        st.session_state.merge_pdf_files = merge_pdf_uploads

        st.write(
            f"{len(merge_pdf_uploads)} file PDF berhasil di-upload."
        )

        # ----------------------------------------------------
        # PREVIEW RENAME
        # ----------------------------------------------------

        rename_preview = []

        for pdf in merge_pdf_uploads:

            original_name = pdf.name
            lower_name = original_name.lower()
            base_name = re.sub(
                r"\.pdf$",
                "",
                original_name,
                flags=re.IGNORECASE
            )

            clean_base = re.sub(
                r"^(01_|02_)",
                "",
                base_name,
                flags=re.IGNORECASE
            )

            if clean_base.lower().startswith("id2"):

                renamed_name = (
                    "01_"
                    + clean_base
                    + ".pdf"
                )

                document_type = "Invoice"

            elif clean_base.lower().startswith("04"):

                renamed_name = (
                    "02_"
                    + clean_base
                    + ".pdf"
                )

                document_type = "Faktur Pajak"

            elif clean_base.lower().startswith("126"):

                renamed_name = original_name
                document_type = "Invoice"

            elif clean_base.lower().startswith(
                "outputtaxinvoice"
            ):

                renamed_name = original_name
                document_type = "Faktur Pajak"

            else:

                renamed_name = original_name
                document_type = "Unknown"

            rename_preview.append({
                "Original File": original_name,
                "Renamed File": renamed_name,
                "Type": document_type
            })

        rename_preview_df = pd.DataFrame(
            rename_preview
        )

        st.subheader("Preview Nama File")

        st.dataframe(
            rename_preview_df,
            use_container_width=True,
            hide_index=True
        )

    # --------------------------------------------------------
    # PROCESS
    # --------------------------------------------------------

    st.subheader("3. Merge")

    can_process_merge = (
        "merge_excel_data" in st.session_state
        and st.session_state.merge_excel_data is not None
        and "merge_invoice_column" in st.session_state
        and "merge_tax_column" in st.session_state
        and merge_pdf_uploads
    )

    if st.button(
        "Merge Invoice + Faktur Pajak",
        type="primary",
        disabled=not can_process_merge,
        key="process_merge_button"
    ):

        merge_df = st.session_state.merge_excel_data
        invoice_column = st.session_state.merge_invoice_column
        tax_column = st.session_state.merge_tax_column
        pdf_files = st.session_state.merge_pdf_files

        merge_results = []
        merged_output_files = []

        progress = st.progress(0)

        total_rows = len(merge_df)

        for row_index, (_, row) in enumerate(
            merge_df.iterrows()
        ):

            invoice_number = str(
                row[invoice_column]
            ).strip()

            tax_number = str(
                row[tax_column]
            ).strip()

            if invoice_number.lower() == "nan":
                invoice_number = ""

            if tax_number.lower() == "nan":
                tax_number = ""

            invoice_matches = find_merge_invoice(
                invoice_number,
                pdf_files
            )

            tax_matches = find_merge_tax(
                tax_number,
                pdf_files
            )

            invoice_pdf = (
                invoice_matches[0]
                if invoice_matches
                else None
            )

            tax_pdf = (
                tax_matches[0]
                if tax_matches
                else None
            )

            result_status = "OK"

            if invoice_pdf is None and tax_pdf is None:
                result_status = "Invoice dan Faktur Pajak tidak ditemukan"

            elif invoice_pdf is None:
                result_status = "Invoice tidak ditemukan"

            elif tax_pdf is None:
                result_status = "Faktur Pajak tidak ditemukan"

            output_name = safe_filename(
                f"{invoice_number}.pdf"
            )

            merged_data = None

            if invoice_pdf is not None and tax_pdf is not None:

                merged_pdf = merge_pdf_files(
                    [
                        invoice_pdf,
                        tax_pdf
                    ]
                )

                merged_data = merged_pdf.getvalue()

                merged_output_files.append({
                    "name": output_name,
                    "data": merged_data
                })

            merge_results.append({
                "Invoice No.": invoice_number,
                "Faktur Pajak": tax_number,
                "Invoice PDF": (
                    invoice_pdf.name
                    if invoice_pdf is not None
                    else "Tidak ditemukan"
                ),
                "Faktur Pajak PDF": (
                    tax_pdf.name
                    if tax_pdf is not None
                    else "Tidak ditemukan"
                ),
                "Status": result_status
            })

            progress.progress(
                (row_index + 1) / total_rows
                if total_rows > 0
                else 1
            )

        st.session_state.merge_results = merge_results
        st.session_state.merge_compiled_files = merged_output_files

        success_count = len(
            merged_output_files
        )

        if success_count > 0:

            st.success(
                f"{success_count} PDF berhasil di-merge."
            )

        else:

            st.warning(
                "Tidak ada pasangan Invoice + Faktur Pajak yang berhasil ditemukan."
            )

    # --------------------------------------------------------
    # RESULT
    # --------------------------------------------------------

    if st.session_state.merge_results is not None:

        st.subheader("4. Hasil Matching")

        result_df = pd.DataFrame(
            st.session_state.merge_results
        )

        st.dataframe(
            result_df,
            use_container_width=True,
            hide_index=True
        )

    # ----------------------------------------------------
    # OUTPUT OPTIONS
    # ----------------------------------------------------

    if (
        st.session_state.merge_compiled_files is not None
        and len(st.session_state.merge_compiled_files) > 0
    ):

        st.subheader("5. Pilihan Output")

        st.write(
            "Pilih format hasil merge yang kamu inginkan."
        )

        merge_output_option = st.radio(
            "Pilih format hasil:",
            [
                "Folder untuk setiap Invoice + Faktur Pajak",
                "File PDF untuk setiap Invoice + Faktur Pajak",
                "Gabungkan semua PDF menjadi 1 file"
            ],
            key="merge_output_option"
        )

        compiled_files = (
            st.session_state.merge_compiled_files
        )

        # ==================================================
        # OPTION 1
        # FOLDER PER COMBINATION
        #
        # Setiap folder berisi:
        # 01_Invoice.pdf
        # 02_FakturPajak.pdf
        # ==================================================

        if merge_output_option == (
            "Folder untuk setiap Invoice + Faktur Pajak"
        ):

            st.info(
                "Setiap folder berisi 2 file PDF: "
                "1 Invoice dan 1 Faktur Pajak."
            )

            folder_zip_buffer = io.BytesIO()

            with zipfile.ZipFile(
                folder_zip_buffer,
                "w",
                zipfile.ZIP_DEFLATED
            ) as zip_file:

                # Ambil file PDF dari session state
                uploaded_merge_pdfs = (
                    st.session_state.get(
                        "merge_pdf_files",
                        None
                    )
                )

                if uploaded_merge_pdfs is None:

                    st.warning(
                        "File PDF belum tersedia."
                    )

                else:

                    for result in (
                        st.session_state.merge_results
                    ):

                        invoice_number = str(
                            result.get(
                                "Invoice No.",
                                ""
                            )
                        ).strip()

                        invoice_file_name = result.get(
                            "Invoice PDF",
                            ""
                        )

                        tax_file_name = result.get(
                            "Faktur Pajak PDF",
                            ""
                        )

                        # Skip jika file tidak ditemukan
                        if (
                            not invoice_file_name
                            or not tax_file_name
                            or invoice_file_name == "Tidak ditemukan"
                            or tax_file_name == "Tidak ditemukan"
                        ):
                            continue

                        # Cari Invoice PDF
                        invoice_pdf = next(
                            (
                                pdf
                                for pdf in uploaded_merge_pdfs
                                if pdf.name == invoice_file_name
                            ),
                            None
                        )

                        # Cari Faktur Pajak PDF
                        tax_pdf = next(
                            (
                                pdf
                                for pdf in uploaded_merge_pdfs
                                if pdf.name == tax_file_name
                            ),
                            None
                        )

                        # Skip jika file tidak ditemukan
                        if (
                            invoice_pdf is None
                            or tax_pdf is None
                        ):
                            continue

                        # Nama folder berdasarkan Invoice No.
                        folder_name = safe_filename(
                            invoice_number
                        )

                        # Nama file Invoice
                        invoice_output_name = (
                            "01_"
                            + safe_filename(
                                os.path.splitext(
                                    invoice_file_name
                                )[0]
                            )
                            + ".pdf"
                        )

                        # Nama file Faktur Pajak
                        tax_output_name = (
                            "02_"
                            + safe_filename(
                                os.path.splitext(
                                    tax_file_name
                                )[0]
                            )
                            + ".pdf"
                        )

                        # Baca Invoice
                        invoice_pdf.seek(0)

                        invoice_data = (
                            invoice_pdf.read()
                        )

                        # Baca Faktur Pajak
                        tax_pdf.seek(0)

                        tax_data = (
                            tax_pdf.read()
                        )

                        # Masukkan Invoice
                        zip_file.writestr(
                            (
                                f"{folder_name}/"
                                f"{invoice_output_name}"
                            ),
                            invoice_data
                        )

                        # Masukkan Faktur Pajak
                        zip_file.writestr(
                            (
                                f"{folder_name}/"
                                f"{tax_output_name}"
                            ),
                            tax_data
                        )

            folder_zip_buffer.seek(0)

            st.download_button(
                label="Download Semua Folder (ZIP)",
                data=folder_zip_buffer,
                file_name=(
                    "Invoice_Faktur_Pajak_By_Folder.zip"
                ),
                mime="application/zip",
                type="primary",
                key="download_merge_folder_zip"
            )

        # ==================================================
        # OPTION 2
        # PDF TERPISAH PER COMBINATION
        #
        # Invoice + Faktur Pajak
        # menjadi 1 PDF per combination
        # ==================================================

        elif merge_output_option == (
            "File PDF untuk setiap Invoice + Faktur Pajak"
        ):

            st.write(
                "Setiap kombinasi Invoice + Faktur Pajak "
                "tersedia sebagai satu file PDF."
            )

            # ----------------------------------------------
            # DOWNLOAD SEMUA PDF SEBAGAI ZIP
            # ----------------------------------------------

            individual_zip_buffer = io.BytesIO()

            with zipfile.ZipFile(
                individual_zip_buffer,
                "w",
                zipfile.ZIP_DEFLATED
            ) as zip_file:

                for file in compiled_files:

                    zip_file.writestr(
                        file["name"],
                        file["data"]
                    )

            individual_zip_buffer.seek(0)

            st.download_button(
                label="Download Semua PDF (ZIP)",
                data=individual_zip_buffer,
                file_name=(
                    "Invoice_Faktur_Pajak_Individual.zip"
                ),
                mime="application/zip",
                type="primary",
                key="download_merge_individual_zip"
            )

            # ----------------------------------------------
            # DOWNLOAD SATU PER SATU
            # ----------------------------------------------

            st.write(
                "Atau download PDF satu per satu:"
            )

            for index, file in enumerate(
                compiled_files
            ):

                st.download_button(
                    label=file["name"],
                    data=file["data"],
                    file_name=file["name"],
                    mime="application/pdf",
                    key=(
                        "download_merge_pdf_"
                        + str(index)
                    )
                )

        # ==================================================
        # OPTION 3
        # SEMUA PDF DIGABUNG MENJADI 1 PDF
        # ==================================================

        else:

            st.write(
                "Semua hasil Invoice + Faktur Pajak "
                "akan digabungkan menjadi satu file PDF."
            )

            all_pdf_files = []

            for file in compiled_files:

                all_pdf_files.append(
                    io.BytesIO(
                        file["data"]
                    )
                )

            # Merge semua combination
            all_merged_pdf = merge_pdf_files(
                all_pdf_files
            )

            all_merged_pdf.seek(0)

            st.download_button(
                label="Download Semua sebagai 1 PDF",
                data=all_merged_pdf,
                file_name=(
                    "Invoice_Faktur_Pajak_All_Merged.pdf"
                ),
                mime="application/pdf",
                type="primary",
                key="download_merge_all_single_pdf"
            )