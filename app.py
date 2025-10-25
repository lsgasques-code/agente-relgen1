import streamlit as st
import pandas as pd
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from datetime import datetime
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload
import io
import json

# --- Configuração da Conta de Serviço do Google (via Streamlit Secrets) ---
# O Streamlit irá carregar o seu segredo "google_service_account"
# (que é um JSON copiado) para esta variável.
try:
    creds_json = st.secrets["google_service_account"]
    scopes = ['https://www.googleapis.com/auth/drive']
    credentials = service_account.Credentials.from_service_account_info(creds_json, scopes=scopes)
    drive_service = build('drive', 'v3', credentials=credentials)
    st.session_state.google_auth_ok = True
except (KeyError, json.JSONDecodeError):
    st.error("Erro: Segredo da Conta de Serviço do Google ('google_service_account') não encontrado ou mal formatado. O App não conseguirá salvar no Google Drive.")
    st.session_state.google_auth_ok = False

# --- Funções de Processamento (O "Cérebro" do seu agente) ---

def process_and_generate_doc(patient_file_obj, kb_file_obj):
    """
    Lê os arquivos, faz o merge, e constrói o documento .docx na memória.
    Retorna o documento como um buffer de bytes e o nome do arquivo.
    """
    
    # --- 1. Ler os dados ---
    try:
        patient_data = pd.read_csv(patient_file_obj)
        kb_data = pd.read_excel(kb_file_obj)
    except Exception as e:
        st.error(f"Erro ao ler os arquivos: {e}")
        return None, None

    # --- 2. Validar colunas ---
    required_patient_cols = ['RSID', 'RESULT']
    required_kb_cols = ['RSID', 'RESULT', 'Description', 'Significado', 'Recomendations', 'Categoria']

    if not all(col in patient_data.columns for col in required_patient_cols):
        st.error(f"Erro: O arquivo do paciente deve conter as colunas: {required_patient_cols}")
        return None, None
    if not all(col in kb_data.columns for col in required_kb_cols):
        st.error(f"Erro: A Base de Conhecimento deve conter as colunas: {required_kb_cols}")
        return None, None

    # --- 3. Preparar e Juntar os Dados ---
    patient_data['RSID'] = patient_data['RSID'].astype(str).str.strip()
    patient_data['RESULT'] = patient_data['RESULT'].astype(str).str.strip()
    kb_data['RSID'] = kb_data['RSID'].astype(str).str.strip()
    kb_data['RESULT'] = kb_data['RESULT'].astype(str).str.strip()
    patient_rsids_set = set(patient_data['RSID'])

    # Merge para manter a ordem da Base de Conhecimento
    merged_data = pd.merge(
        kb_data,
        patient_data,
        on=['RSID', 'RESULT'],
        how='inner',
        suffixes=('_kb', '_patient')
    )

    # --- 4. Construir o Documento DOCX ---
    doc = Document()
    doc.styles['Normal'].font.name = 'Arial'
    doc.styles['Normal'].font.size = Pt(11)
    categoria_map = {0: "BIOTIPO", 1: "RISCO DETECTADO", 2: "HETEROZIGOTO", 3: "RISCO NÃO DETECTADO"}

    # Adicionar achados encontrados
    for index, row in merged_data.iterrows():
        # ... (Lógica de formatação do docx - idêntica à do Colab) ...
        report_rsid = row['RSID']
        report_result = row['RESULT']
        description = row['Description']
        significado = row['Significado']
        recomendations = row['Recomendations']
        categoria_val = row['Categoria']
        categoria_texto = categoria_map.get(categoria_val, f"Valor inválido: {categoria_val}")

        p_title = doc.add_paragraph()
        run_title = p_title.add_run(f"{description} - {report_rsid} ({report_result})")
        run_title.bold = True
        run_title.font.size = Pt(12)
        p_sig = doc.add_paragraph(str(significado))
        p_sig.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
        p_rec = doc.add_paragraph(str(recomendations))
        p_rec.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
        doc.add_paragraph(categoria_texto)
        doc.add_paragraph()

    # Adicionar "Não Encontrados"
    kb_rsids_set = set(kb_data['RSID'])
    rsids_nao_encontrados = kb_rsids_set - patient_rsids_set
    if rsids_nao_encontrados:
        p_header = doc.add_paragraph()
        run_header = p_header.add_run("\nPOLIMORFISMOS NÃO ENCONTRADOS")
        run_header.bold = True
        run_header.font.size = Pt(13)
        kb_descriptions = kb_data[['RSID', 'Description']].drop_duplicates(subset=['RSID']).set_index('RSID')
        for rsid in sorted(list(rsids_nao_encontrados)):
            desc = kb_descriptions.loc[rsid, 'Description'] if rsid in kb_descriptions.index else "(Descrição não encontrada)"
            doc.add_paragraph(f"{rsid} - {desc}")

    # --- 5. Salvar o documento na memória ---
    doc_buffer = io.BytesIO()
    doc.save(doc_buffer)
    doc_buffer.seek(0)
    
    # Gerar nome do arquivo dinâmico
    timestamp_str = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    output_gdoc_name = f"Relatório Genético - {timestamp_str}"
    
    return doc_buffer, output_gdoc_name

def upload_to_gdrive(doc_buffer, file_name, drive_service):
    """
    Faz o upload do buffer do documento para o Google Drive e o converte.
    Retorna o link da web do arquivo.
    """
    file_metadata = {
        'name': file_name,
        'mimeType': 'application/vnd.google-apps.document' # Converte para Google Doc
    }
    media = MediaFileUpload(
        doc_buffer,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        resumable=True
    )
    file = drive_service.files().create(
        body=file_metadata,
        media_body=media,
        fields='id, webViewLink'
    ).execute()
    return file.get('webViewLink')

# --- Interface Gráfica do Streamlit (O "Rosto" do seu agente) ---

st.set_page_config(page_title="Gerador de Relatório Genético", layout="wide")
st.title("🧬 Agente Gerador de Relatório Genético")

st.markdown("Este aplicativo automatiza a criação de relatórios genéticos com base em um arquivo do paciente e uma base de conhecimento.")

# --- Área de Upload ---
col1, col2 = st.columns(2)
with col1:
    patient_file = st.file_uploader("1. Faça o upload do arquivo CSV do Paciente", type="csv")
with col2:
    kb_file = st.file_uploader("2. Faça o upload do arquivo XLSX da Base de Conhecimento", type="xlsx")

# --- Botão de Execução ---
if st.button("Gerar Relatório", type="primary", disabled=(not st.session_state.google_auth_ok)):
    
    if patient_file is not None and kb_file is not None:
        if not st.session_state.google_auth_ok:
            st.error("A autenticação do Google falhou. Não é possível gerar o relatório.")
        else:
            try:
                with st.spinner("Processando... Lendo arquivos e comparando dados..."):
                    doc_buffer, output_name = process_and_generate_doc(patient_file, kb_file)
                
                if doc_buffer:
                    with st.spinner(f"Quase lá... Salvando '{output_name}' no seu Google Drive..."):
                        file_link = upload_to_gdrive(doc_buffer, output_name, drive_service)
                    
                    st.success(f"Relatório '{output_name}' gerado com sucesso!")
                    st.link_button("Clique aqui para abrir o Google Doc", file_link)
            
            except Exception as e:
                st.exception(f"Ocorreu um erro inesperado: {e}")
    else:
        st.warning("Por favor, faça o upload de AMBOS os arquivos (Paciente e Base de Conhecimento) antes de gerar.")