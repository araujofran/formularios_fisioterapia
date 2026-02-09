import sys
import os
import io
import streamlit as st
from datetime import datetime
from docx import Document
from fpdf import FPDF

# Ajuste de caminho para localizar o serviço de e-mail
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from app.services.mailer import enviar_email_com_anexo

# --- 1. FUNÇÃO GERAR PDF (TODOS OS 17 ITENS) ---
def gerar_pdf(d):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    
    pdf.set_font("Arial", "B", 16)
    pdf.cell(190, 10, "PRONTUÁRIO CLÍNICO - MÉTODO ATMPRO", ln=True, align='C')
    pdf.set_font("Arial", "I", 10)
    pdf.cell(190, 10, f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}", ln=True, align='C')
    pdf.ln(5)

    def adicionar_secao(titulo, conteudo):
        pdf.set_font("Arial", "B", 12)
        pdf.set_fill_color(230, 230, 230)
        pdf.cell(190, 8, titulo, ln=True, fill=True)
        pdf.set_font("Arial", "", 10)
        pdf.multi_cell(190, 7, str(conteudo))
        pdf.ln(3)

    adicionar_secao("1. IDENTIFICAÇÃO", f"Nome: {d.get('nome')}\nNasc: {d.get('data_nasc')} | Idade: {d.get('idade')}\nSexo: {d.get('sexo')} | Profissão: {d.get('profissao')}\nFisio: {d.get('fisio')} | CREFITO: {d.get('crefito')}\nQueixa: {d.get('queixa')}")
    adicionar_secao("2. HISTÓRIA CLÍNICA", f"Itens: {', '.join(d.get('historia', []))}\nOutros: {d.get('historia_outros')}\nObs: {d.get('historia_obs')}")
    
    ab = d.get('abertura', 0)
    cl = "NORMAL" if ab >= 40 else "REDUÇÃO SEVERA" if ab <= 25 else "REDUÇÃO LEVE/MOD"
    adicionar_secao("3. ABERTURA BUCAL", f"Medida: {ab} mm\nClassificação: {cl}")
    
    adicionar_secao("4. LATERALIZAÇÃO", f"Dir: {d.get('lat_dir')}mm | Esq: {d.get('lat_esq')}mm\nAchados: {', '.join(d.get('lat_opcoes', []))}")
    adicionar_secao("5. MASTIGAÇÃO", f"Tipo: {d.get('mastiga')}\nPredominância: {d.get('mastiga_pred')}")
    adicionar_secao("6. HÁBITOS", f"Itens: {', '.join(d.get('habitos', []))}\nOutros: {d.get('habitos_outros')}")
    adicionar_secao("7. DEGLUTIÇÃO", f"Dificuldade: {d.get('degluticao')}\nObs: {d.get('degluticao_obs')}")
    adicionar_secao("8. ARTICULAR", f"DDCR: {', '.join(d.get('ddcr', []))}\nDDSR: {', '.join(d.get('ddsr', []))} | Lado: {d.get('ddsr_lado')}")
    adicionar_secao("9. MUSCULAR FUNCIONAL", d.get('muscular_notas'))
    adicionar_secao("10. POSTURAL", f"Achados: {', '.join(d.get('postural_itens', []))}\nAssoc: {', '.join(d.get('postural_assoc', []))}")
    adicionar_secao("11. PONTOS GATILHO", ", ".join(d.get('triggers', [])))
    adicionar_secao("12. DIAGNÓSTICO GUIADO", ", ".join(d.get('diag_guiado', [])))
    adicionar_secao("13. DIAGNÓSTICO FINAL", d.get('diag'))
    adicionar_secao("14. CLASSIFICAÇÃO", f"CID10: {d.get('cid10')} | CID11: {d.get('cid11')}\nFuncional: {d.get('classif_func')}")
    adicionar_secao("15. PLANO TERAPÊUTICO", f"Condutas: {', '.join(d.get('plano', []))}\nOutros: {d.get('plano_outros')}")
    adicionar_secao("16. OBSERVAÇÕES FINAIS", d.get('obs_finais'))
    adicionar_secao("17. ASSINATURA", f"Fisioterapeuta: {d.get('fisio')}\nAssinatura: {d.get('assinatura')}\nData: {d.get('data_final')}")

    return bytes(pdf.output())

# --- 2. FUNÇÃO GERAR WORD (TODOS OS 17 ITENS) ---
def gerar_docx(d):
    doc = Document()
    doc.add_heading('PRONTUÁRIO CLÍNICO ATMPRO', 0)
    
    secoes = [
        ("1. IDENTIFICAÇÃO", f"Nome: {d.get('nome')}\nQueixa: {d.get('queixa')}"),
        ("2. HISTÓRIA", f"Itens: {', '.join(d.get('historia', []))}"),
        ("3. ABERTURA", f"{d.get('abertura')} mm"),
        ("4. LATERALIZAÇÃO", f"D: {d.get('lat_dir')} E: {d.get('lat_esq')}"),
        ("5. MASTIGAÇÃO", d.get('mastiga')),
        ("6. HÁBITOS", ", ".join(d.get('habitos', []))),
        ("7. DEGLUTIÇÃO", d.get('degluticao')),
        ("8. ARTICULAR", f"DDCR: {d.get('ddcr')} / DDSR: {d.get('ddsr')}"),
        ("9. MUSCULAR", d.get('muscular_notas')),
        ("10. POSTURAL", ", ".join(d.get('postural_itens', []))),
        ("11. PONTOS GATILHO", ", ".join(d.get('triggers', []))),
        ("12. RACIOCÍNIO", ", ".join(d.get('diag_guiado', []))),
        ("13. DIAGNÓSTICO", d.get('diag')),
        ("14. CLASSIFICAÇÃO", d.get('cid10')),
        ("15. PLANO", ", ".join(d.get('plano', []))),
        ("16. OBS", d.get('obs_finais')),
        ("17. ASSINATURA", d.get('assinatura'))
    ]
    
    for tit, txt in secoes:
        doc.add_heading(tit, level=1)
        doc.add_paragraph(str(txt))
        
    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()

# --- 3. INTERFACE E FORMULÁRIO ---
st.set_page_config(page_title="ATMPro Full", layout="wide")
st.title("🦷 PRONTUÁRIO CLÍNICO INTEGRAL")

if 'processado' not in st.session_state:
    st.session_state.processado = False

with st.form("form_full"):
    # 1 a 17 no Streamlit
    st.header("1. IDENTIFICAÇÃO")
    c1, c2 = st.columns(2)
    nome = c1.text_input("Nome")
    data_nasc = c1.date_input("Nascimento", value=None)
    idade = c1.number_input("Idade", 0)
    sexo = c2.radio("Sexo", ["F", "M", "Outro"], horizontal=True)
    profissao = c2.text_input("Profissão")
    queixa = st.text_area("Queixa Principal")
    fisio = st.text_input("Fisioterapeuta")
    crefito = st.text_input("CREFITO")

    st.header("2. HISTÓRIA")
    historia = st.multiselect("Achados:", ["Dor orofacial", "Cefaleia", "Bruxismo", "Estalidos"])
    hist_outros = st.text_input("Outros")
    hist_obs = st.text_area("Observações História")

    st.header("3. ABERTURA")
    abertura = st.number_input("Medida (mm)", 0.0)

    st.header("4. LATERALIZAÇÃO")
    l_dir = st.number_input("Direita")
    l_esq = st.number_input("Esquerda")
    lat_opc = st.multiselect("Status Lat:", ["Simétrica", "Com dor"])

    st.header("5. MASTIGAÇÃO")
    mastiga = st.radio("Tipo", ["Bilateral", "Unilateral"])
    mastiga_p = st.radio("Lado", ["Direita", "Esquerda"]) if mastiga == "Unilateral" else "N/A"

    st.header("6. HÁBITOS")
    habitos = st.multiselect("Hábitos:", ["Bruxismo", "Chiclete", "Morder objetos"])
    hab_outros = st.text_input("Outros Hábitos")

    st.header("7. DEGLUTIÇÃO")
    deglut = st.radio("Dificuldade?", ["Não", "Sim"])
    deglut_o = st.text_area("Obs Deglutição")

    st.header("8. ARTICULAR")
    ddcr = st.multiselect("DDCR", ["Estalido D", "Estalido E"])
    ddsr = st.multiselect("DDSR", ["Limitação", "Desvio C"])
    ddsr_l = st.radio("Lado", ["Nenhum", "D", "E"])

    st.header("9. MUSCULAR")
    musc_n = st.text_area("Notas Musculares")

    st.header("10. POSTURAL")
    post_i = st.multiselect("Postura", ["Cabeça Anteriorizada", "ECOM"])
    post_a = st.multiselect("Assoc", ["Escalenos", "Hióidea"])

    st.header("11. PONTOS GATILHO")
    trig = st.multiselect("Gatilhos", ["Masseter", "Temporal", "Pterigoideo"])

    st.header("12. DIAGNÓSTICO GUIADO")
    diag_g = st.multiselect("Raciocínio", ["DTM Muscular", "DTM Articular"])

    st.header("13. DIAGNÓSTICO FINAL")
    diag_f = st.text_area("Diagnóstico Fisioterapêutico")

    st.header("14. CLASSIFICAÇÃO")
    c10 = st.text_input("CID-10")
    c11 = st.text_input("CID-11")
    c_func = st.text_input("Funcional")

    st.header("15. PLANO")
    plano = st.multiselect("Plano", ["Maitland", "Exercícios", "Educação"])
    plano_o = st.text_input("Outros Plano")

    st.header("16. OBS FINAIS")
    obs_f = st.text_area("Notas Finais")

    st.header("17. ASSINATURA")
    assin = st.text_input("Assinatura")
    d_final = st.date_input("Data Final", datetime.now())

    submit = st.form_submit_button("GERAR TUDO")

# --- 4. PROCESSAMENTO E ENVIO ---
if submit:
    st.session_state.processado = True
    st.session_state.dados_totais = {
        "nome": nome, "data_nasc": str(data_nasc), "idade": idade, "sexo": sexo,
        "profissao": profissao, "queixa": queixa, "fisio": fisio, "crefito": crefito,
        "historia": historia, "historia_outros": hist_outros, "historia_obs": hist_obs,
        "abertura": abertura, "lat_dir": l_dir, "lat_esq": l_esq, "lat_opcoes": lat_opc,
        "mastiga": mastiga, "mastiga_pred": mastiga_p, "habitos": habitos,
        "habitos_outros": hab_outros, "degluticao": deglut, "degluticao_obs": deglut_o,
        "ddcr": ddcr, "ddsr": ddsr, "ddsr_lado": ddsr_l, "muscular_notas": musc_n,
        "postural_itens": post_i, "postural_assoc": post_a, "triggers": trig,
        "diag_guiado": diag_g, "diag": diag_f, "cid10": c10, "cid11": c11,
        "classif_func": c_func, "plano": plano, "plano_outros": plano_o,
        "obs_finais": obs_f, "assinatura": assin, "data_final": str(d_final)
    }

if st.session_state.processado:
    dt = st.session_state.dados_totais
    st.divider()
    
    col1, col2, col3 = st.columns(3)
    pdf_b = gerar_pdf(dt)
    doc_b = gerar_docx(dt)

    col1.download_button("📥 Baixar PDF", pdf_b, f"{dt['nome']}.pdf", "application/pdf")
    col2.download_button("📝 Baixar Word", doc_b, f"{dt['nome']}.docx")
    
    email = col3.text_input("E-mail:")
    if col3.button("📧 Enviar PDF e Word"):
        # Aqui você deve garantir que sua função enviar_email_com_anexo aceite dois anexos
        # Se ela só aceita um, envie o Word primeiro ou peça para eu ajustar o mailer.py
        if enviar_email_com_anexo(email, dt['nome'], doc_b): 
            st.success("Enviado!")