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

# ==========================================
# 1. FUNÇÕES DE EXPORTAÇÃO - SISTEMA 1 (ATM)
# ==========================================

def gerar_pdf(d):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_font("Arial", "B", 16)
    pdf.cell(190, 10, "PRONTUÁRIO CLÍNICO ATM - MÉTODO ATMPRO", ln=True, align='C')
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
    adicionar_secao("17. ASSINATURA", f"Assinatura: {d.get('assinatura')}\nData: {d.get('data_final')}")
    return bytes(pdf.output())

def gerar_docx(d):
    doc = Document()
    doc.add_heading('🦷 PRONTUÁRIO CLÍNICO INTEGRAL - ATM', 0)
    
    # 1. IDENTIFICAÇÃO
    doc.add_heading('1. IDENTIFICAÇÃO DO PACIENTE', level=1)
    p = doc.add_paragraph()
    p.add_run('Nome: ').bold = True
    p.add_run(f"{d.get('nome')}\n")
    p.add_run('Nascimento: ').bold = True
    p.add_run(f"{d.get('data_nasc')}\n")
    p.add_run('Idade: ').bold = True
    p.add_run(f"{d.get('idade')} anos | ")
    p.add_run('Sexo: ').bold = True
    p.add_run(f"{d.get('sexo')}\n")
    p.add_run('Profissão: ').bold = True
    p.add_run(f"{d.get('profissao')}\n")
    p.add_run('Fisioterapeuta: ').bold = True
    p.add_run(f"{d.get('fisio')} | ")
    p.add_run('CREFITO: ').bold = True
    p.add_run(f"{d.get('crefito')}\n")
    p.add_run('Queixa Principal: ').bold = True
    p.add_run(f"{d.get('queixa')}")

    # 2. HISTÓRIA
    doc.add_heading('2. HISTÓRIA CLÍNICA RELEVANTE', level=1)
    doc.add_paragraph(f"Achados: {', '.join(d.get('historia', []))}")
    doc.add_paragraph(f"Outros: {d.get('historia_outros')}")
    doc.add_paragraph(f"Observações: {d.get('historia_obs')}")

    # 3 e 4. CINEMÁTICA
    doc.add_heading('3 e 4. AVALIAÇÃO DA MOBILIDADE', level=1)
    doc.add_paragraph(f"Abertura Bucal: {d.get('abertura')} mm")
    doc.add_paragraph(f"Lateralização: Direita {d.get('lat_dir')}mm | Esquerda {d.get('lat_esq')}mm")
    doc.add_paragraph(f"Status Lat: {', '.join(d.get('lat_opcoes', []))}")

    # 5, 6 e 7. FUNÇÕES
    doc.add_heading('5, 6 e 7. PADRÕES FUNCIONAIS E HÁBITOS', level=1)
    doc.add_paragraph(f"Mastigação: {d.get('mastiga')} (Lado: {d.get('mastiga_pred')})")
    doc.add_paragraph(f"Hábitos Parafuncionais: {', '.join(d.get('habitos', []))} | Outros: {d.get('habitos_outros')}")
    doc.add_paragraph(f"Deglutição: {d.get('degluticao')} | Obs: {d.get('degluticao_obs')}")

    # 8, 9, 10 e 11. EXAME FÍSICO DETALHADO
    doc.add_heading('8 a 11. EXAME FÍSICO (ARTICULAR / MUSCULAR / POSTURAL)', level=1)
    doc.add_paragraph(f"Articular DDCR: {', '.join(d.get('ddcr', []))}")
    doc.add_paragraph(f"Articular DDSR: {', '.join(d.get('ddsr', []))} (Lado: {d.get('ddsr_lado')})")
    doc.add_paragraph(f"Notas Musculares: {d.get('muscular_notas')}")
    doc.add_paragraph(f"Postural: {', '.join(d.get('postural_itens', []))} | Assoc: {', '.join(d.get('postural_assoc', []))}")
    doc.add_paragraph(f"Pontos Gatilho (Triggers): {', '.join(d.get('triggers', []))}")

    # 12 e 13. DIAGNÓSTICO
    doc.add_heading('12 e 13. CONCLUSÃO E DIAGNÓSTICO', level=1)
    doc.add_paragraph(f"Raciocínio Clínico: {', '.join(d.get('diag_guiado', []))}")
    p_diag = doc.add_paragraph()
    p_diag.add_run('DIAGNÓSTICO FINAL: ').bold = True
    p_diag.add_run(d.get('diag'))

    # 14, 15 e 16. CONDUTA
    doc.add_heading('14 a 16. CLASSIFICAÇÃO E PLANO TERAPÊUTICO', level=1)
    doc.add_paragraph(f"CID-10: {d.get('cid10')} | CID-11: {d.get('cid11')} | Funcional: {d.get('classif_func')}")
    doc.add_paragraph(f"Plano Terapêutico: {', '.join(d.get('plano', []))} | Outros: {d.get('plano_outros')}")
    doc.add_paragraph(f"Observações Finais: {d.get('obs_finais')}")

    # 17. ASSINATURA
    doc.add_heading('17. ASSINATURA E RESPONSABILIDADE', level=1)
    doc.add_paragraph(f"Assinatura: {d.get('assinatura')}")
    doc.add_paragraph(f"Data Final: {d.get('data_final')}")

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()

# ==========================================
# 2. FUNÇÕES DE EXPORTAÇÃO - SISTEMA 2 (CEFALEIAS)
# ==========================================


def gerar_pdf_cefaleia(d):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", "B", 16)
    pdf.cell(190, 10, "PRONTUÁRIO DE CEFALEIAS - MÉTODO ATMPRO", ln=True, align='C')
    pdf.ln(5)
    
    def adicionar(tit, cont):
        pdf.set_font("Arial", "B", 12)
        pdf.cell(190, 8, tit, ln=True, fill=False)
        pdf.set_font("Arial", "", 10)
        pdf.multi_cell(190, 7, str(cont))
        pdf.ln(2)

    adicionar("IDENTIFICAÇÃO", f"Nome: {d.get('nome')}\nData: {d.get('data')}")
    if d.get('red_flags'):
        pdf.set_text_color(255, 0, 0)
        adicionar("🚨 RED FLAGS DETECTADAS", ", ".join(d.get('red_flags')))
        pdf.set_text_color(0, 0, 0)
    adicionar("ANAMNESE", f"Queixa: {d.get('queixa')}\nPadrão: {d.get('padrao')}")
    adicionar("EXAME FÍSICO", f"Teste FRT: {d.get('frt')}\nCCFT: {d.get('ccft')}s | Extensores: {d.get('extensores')}s")
    adicionar("CONCLUSÃO", f"Hipótese: {', '.join(d.get('diag', []))}\nPerfil: {d.get('noci')}\nConduta: {d.get('conduta')}")
    return bytes(pdf.output())
def gerar_docx_cefaleia(d):
    doc = Document()
    doc.add_heading('📘 PRONTUÁRIO DE CEFALEIAS - MÉTODO ATMPRO', 0)
    
    # 1. IDENTIFICAÇÃO
    doc.add_heading('IDENTIFICAÇÃO', level=1)
    p_id = doc.add_paragraph()
    p_id.add_run('Nome: ').bold = True
    p_id.add_run(f"{d.get('nome')}\n")
    p_id.add_run('Idade: ').bold = True
    p_id.add_run(f"{d.get('idade')} anos\n")
    p_id.add_run('Data: ').bold = True
    p_id.add_run(f"{d.get('data')}")

    # 2. TRIAGEM DE SEGURANÇA
    doc.add_heading('🚨 TRIAGEM DE SEGURANÇA (RED FLAGS & VASCULAR)', level=1)
    
    # Red Flags
    p_rf = doc.add_paragraph()
    p_rf.add_run('Sinais de Alerta (SNNOOP10): ').bold = True
    flags = d.get('red_flags', [])
    p_rf.add_run(", ".join(flags) if flags else "Nenhum sinal detectado.")
    
    # Vascular
    p_vasc = doc.add_paragraph()
    p_vasc.add_run('Vascular (5D/3N): ').bold = True
    vasc = d.get('insuf_vascular', [])
    p_vasc.add_run(", ".join(vasc) if vasc else "Nenhuma alteração vascular detectada.")

    # 3. CARACTERÍSTICAS DA DOR
    doc.add_heading('CARACTERÍSTICAS DA DOR', level=1)
    doc.add_paragraph(f"Queixa: {d.get('queixa')}")
    doc.add_paragraph(f"Padrão Temporal: {d.get('padrao')}")

    # 4. EXAME FÍSICO
    doc.add_heading('EXAME FÍSICO E TESTES FUNCIONAIS', level=1)
    doc.add_paragraph(f"Teste de Flexão-Rotação (FRT): {d.get('frt')}")
    doc.add_paragraph(f"CCFT (Flexores Profundos): {d.get('ccft')} segundos")
    doc.add_paragraph(f"Endurance Extensores: {d.get('extensores')} segundos")

    # 5. CONCLUSÃO
    doc.add_heading('CONCLUSÃO E CONDUTA', level=1)
    doc.add_paragraph(f"Hipótese Diagnóstica: {', '.join(d.get('diag', []))}")
    doc.add_paragraph(f"Perfil Nociceptivo: {d.get('noci')}")
    
    p_cond = doc.add_paragraph()
    p_cond.add_run('CONDUTA PROPOSTA: ').bold = True
    p_cond.add_run(f"{d.get('conduta')}")

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()
# ==========================================
# 3. FUNÇÕES DE EXPORTAÇÃO - SISTEMA 3 (DTM)
# ==========================================
def gerar_pdf_dtm(d):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    
    # Cabeçalho
    pdf.set_font("Arial", "B", 16)
    pdf.cell(190, 10, "PRONTUÁRIO DTM - MÉTODO ATMPRO (DC/TMD)", ln=True, align='C')
    pdf.set_font("Arial", "I", 10)
    pdf.cell(190, 10, f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}", ln=True, align='C')
    pdf.ln(5)

    def adicionar_secao(titulo, conteudo, cor_fundo=(230, 230, 230)):
        pdf.set_font("Arial", "B", 12)
        pdf.set_fill_color(*cor_fundo)
        pdf.cell(190, 8, titulo, ln=True, fill=True)
        pdf.set_font("Arial", "", 10)
        pdf.multi_cell(190, 7, str(conteudo))
        pdf.ln(3)

    # 1. IDENTIFICAÇÃO
    adicionar_secao("1. IDENTIFICAÇÃO", f"Paciente: {d.get('nome')}\nData da Avaliação: {d.get('data')}\nQueixa: {d.get('queixa')}")

    # 2. TRIAGEM E SINTOMAS
    triagem = f"Dor (30 dias): {d.get('dor_frequencia')}\nLocais: {', '.join(d.get('locais_dor', []))}\n"
    triagem += f"Rigidez Matinal: {d.get('rigidez')}\nTravamento: {d.get('travamento')}\nRuídos Relatados: {d.get('ruidos')}"
    adicionar_secao("2. TRIAGEM DE SINTOMAS", triagem)

    # 3. EXAME FÍSICO ARTICULAR
    ab_ativa = d.get('ab_ativa', 0)
    ab_passiva = d.get('ab_passiva', 0)
    dif = ab_passiva - ab_ativa
    exame_art = f"Abertura Ativa: {ab_ativa} mm\nAbertura Passiva: {ab_passiva} mm (Diferença: {dif} mm)\nPadrão de Abertura: {d.get('padrao_ab')}"
    adicionar_secao("3. EXAME FÍSICO ARTICULAR", exame_art)

    # 4. PALPAÇÃO E TESTES
    testes = f"Músculos Dolorosos: {', '.join(d.get('musculos_dor', []))}\n"
    testes += f"Dor Articular: {', '.join(d.get('articular_dor', []))}\n"
    testes += f"Teste de Carga: {d.get('teste_carga')}\nAchados Cervicais: {', '.join(d.get('triagem_cervical', []))}"
    adicionar_secao("4. PALPAÇÃO E TESTES DIFERENCIAIS", testes)

    # 5. ÍNDICE DE FONSECA (RESULTADO)
    pontos = d.get('fonseca', 0)
    classif_f = "DTM SEVERA" if pontos >= 70 else "DTM MODERADA" if pontos >= 45 else "DTM LEVE" if pontos >= 20 else "SEM DTM"
    adicionar_secao("5. ÍNDICE ANAMNÉSICO DE FONSECA", f"Pontuação Total: {pontos} pontos\nClassificação: {classif_f}", cor_fundo=(255, 235, 156))

    # 6. CONCLUSÃO DIAGNÓSTICA
    adicionar_secao("6. CONCLUSão DIAGNÓSTICA (DC/TMD)", f"Diagnósticos: {', '.join(d.get('diag', []))}")

    # Assinatura
    pdf.ln(10)
    pdf.set_font("Arial", "B", 10)
    pdf.cell(190, 7, "________________________________________________", ln=True, align='C')
    pdf.cell(190, 7, "Assinatura do Profissional Responsável", ln=True, align='C')

    return bytes(pdf.output())
# --- FUNÇÃO WORD SISTEMA 3 (DTM) ---
def gerar_docx_dtm(d):
    doc = Document()
    doc.add_heading('📘 PRONTUÁRIO DE DTM - MÉTODO ATMPRO', 0)
    
    # IDENTIFICAÇÃO
    doc.add_heading('IDENTIFICAÇÃO', level=1)
    p = doc.add_paragraph()
    p.add_run('Nome do Paciente: ').bold = True
    p.add_run(f"{d.get('nome')}\n")
    p.add_run('Data da Avaliação: ').bold = True
    p.add_run(f"{d.get('data')}\n")
    p.add_run('Queixa Principal: ').bold = True
    p.add_run(f"{d.get('queixa')}")

    # TRIAGEM
    doc.add_heading('TRIAGEM DE SINTOMAS (30 dias)', level=1)
    doc.add_paragraph(f"Frequência da Dor: {d.get('dor_frequencia')}")
    doc.add_paragraph(f"Local da Dor: {', '.join(d.get('locais_dor', []))}")
    doc.add_paragraph(f"Rigidez Matinal: {d.get('rigidez')} | Travamento: {d.get('travamento')}")
    doc.add_paragraph(f"Ruídos Relatados: {d.get('ruidos')}")

    # EXAME FÍSICO
    doc.add_heading('EXAME FÍSICO ARTICULAR', level=1)
    doc.add_paragraph(f"Abertura Ativa: {d.get('ab_ativa')} mm")
    doc.add_paragraph(f"Abertura Máxima Assistida: {d.get('ab_passiva')} mm")
    doc.add_paragraph(f"Padrão de Abertura: {d.get('padrao_ab')}")

    # PALPAÇÃO E TESTES
    doc.add_heading('MAPA DE DOR E TESTES', level=1)
    doc.add_paragraph(f"Músculos Dolorosos: {', '.join(d.get('musculos_dor', []))}")
    doc.add_paragraph(f"Dor Articular: {', '.join(d.get('articular_dor', []))}")
    doc.add_paragraph(f"Teste de Carga: {d.get('teste_carga')}")
    doc.add_paragraph(f"Achados Cervicais: {', '.join(d.get('triagem_cervical', []))}")

    # FONSECA (DETALHADO)
    doc.add_heading('ÍNDICE ANAMNÉSICO DE FONSECA', level=1)
    pontos = d.get('fonseca', 0)
    classif = "DTM SEVERA" if pontos >= 70 else "DTM MODERADA" if pontos >= 45 else "DTM LEVE" if pontos >= 20 else "SEM DTM"
    doc.add_paragraph(f"PONTUAÇÃO TOTAL: {pontos} pontos")
    doc.add_paragraph(f"CLASSIFICAÇÃO: {classif}").bold = True

    # CONCLUSÃO
    doc.add_heading('CONCLUSÃO DIAGNÓSTICA', level=1)
    doc.add_paragraph(f"Diagnósticos: {', '.join(d.get('diag', []))}")

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()


#===============================================
# 4.FUNÇÃO EXPORTAÇÃO ZUMBIDO
#===============================================
def gerar_pdf_zumbido(d):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", "B", 16)
    pdf.cell(190, 10, "PRONTUÁRIO DE ZUMBIDO - MÉTODO ATMPRO", ln=True, align='C')
    pdf.ln(5)

    def add_sec(tit, cont):
        pdf.set_font("Arial", "B", 12)
        pdf.cell(190, 8, tit, ln=True, fill=False)
        pdf.set_font("Arial", "", 10)
        pdf.multi_cell(190, 7, str(cont))
        pdf.ln(2)

    add_sec("1. IDENTIFICAÇÃO", f"Nome: {d.get('nome')}\nLado do Zumbido: {d.get('lado')}\nTipo de Som: {', '.join(d.get('tipo', []))}")
    add_sec("2. TRIAGEM SOMATOSSENSORIAL", f"Modulação Mandibular: {d.get('mod_mand')}\nModulação Cervical: {d.get('mod_cerv')}\nModulação por Toque: {d.get('mod_toque')}")
    add_sec("3. IMPACTO (THI)", f"Pontuação no THI Simplificado: {d.get('thi')} pontos")
    add_sec("4. CONDUTA", d.get('conduta'))
    add_sec("5. ASSINATURA", d.get('assinatura'))
    
    return bytes(pdf.output())
def gerar_docx_zumbido(d):
    doc = Document()
    doc.add_heading('📘 PRONTUÁRIO DE ZUMBIDO - MÉTODO ATMPRO', 0)
    
    doc.add_heading('1. IDENTIFICAÇÃO E ANAMNESE', level=1)
    doc.add_paragraph(f"Paciente: {d.get('nome')} | Data: {d.get('data')}")
    doc.add_paragraph(f"Lateralidade: {d.get('lado')}")
    doc.add_paragraph(f"Tipo do Som: {', '.join(d.get('tipo', []))}")

    doc.add_heading('2. IMPACTO DO ZUMBIDO (THI)', level=1)
    doc.add_paragraph(f"Escore THI: {d.get('thi')} pontos")

    doc.add_heading('3. TRIAGEM SOMATOSSENSORIAL (MODULAÇÃO)', level=1)
    doc.add_paragraph(f"Mudança com Mov. Mandibulares: {d.get('mod_mand')}")
    doc.add_paragraph(f"Mudança com Mov. Cervicais: {d.get('mod_cerv')}")
    doc.add_paragraph(f"Mudança com Toque/Pressão: {d.get('mod_toque')}")

    doc.add_heading('4. CONCLUSÃO E CONDUTA', level=1)
    doc.add_paragraph(f"Conduta Proposta: {d.get('conduta')}")
    doc.add_paragraph(f"Assinatura: {d.get('assinatura')}")

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()

# ==========================================
# 5. INTERFACE PRINCIPAL E NAVEGAÇÃO
# ==========================================

st.set_page_config(page_title="ATMPro Full", layout="wide")

with st.sidebar:
    st.image("https://cdn-icons-png.flaticon.com/512/3467/3467830.png", width=80)
    st.title("Menu ATMPro")
    opcao = st.selectbox("Escolha o Prontuário:", [
        "1-Avaliação ATM'S", 
        "2-Cefaleias (ATMPRO)", 
        "3-DTM (ATMPRO)", 
        "4-Zumbido (ATMPRO)"
    ])
    st.divider()
    st.info("Fisioterapeuta: Francisco Ferreira")

# --- LÓGICA SISTEMA 1: ATM ---
if opcao == "1-Avaliação ATM'S":
    st.title("🦷 PRONTUÁRIO CLÍNICO INTEGRAL - ATM")
    
    if 'processado' not in st.session_state: st.session_state.processado = False

    with st.form("form_full"):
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

    if submit:
        st.session_state.processado = True
        st.session_state.dados_totais = {
            "nome": nome, "data_nasc": str(data_nasc), "idade": idade, "sexo": sexo, "profissao": profissao,
            "queixa": queixa, "fisio": fisio, "crefito": crefito, "historia": historia,
            "historia_outros": hist_outros, "historia_obs": hist_obs, "abertura": abertura,
            "lat_dir": l_dir, "lat_esq": l_esq, "lat_opcoes": lat_opc, "mastiga": mastiga,
            "mastiga_pred": mastiga_p, "habitos": habitos, "habitos_outros": hab_outros,
            "degluticao": deglut, "degluticao_obs": deglut_o, "ddcr": ddcr, "ddsr": ddsr,
            "ddsr_lado": ddsr_l, "muscular_notas": musc_n, "postural_itens": post_i,
            "postural_assoc": post_a, "triggers": trig, "diag_guiado": diag_g,
            "diag": diag_f, "cid10": c10, "cid11": c11, "classif_func": c_func,
            "plano": plano, "plano_outros": plano_o, "obs_finais": obs_f,
            "assinatura": assin, "data_final": str(d_final)
        }

    if st.session_state.get('processado') and opcao == "1-Avaliação ATM'S":
        dt = st.session_state.dados_totais
        st.divider()
        st.success(f"Relatório de {dt['nome']} Processado!")
        c1, c2, c3 = st.columns(3)
        pdf_b = gerar_pdf(dt)
        doc_b = gerar_docx(dt)
        c1.download_button("📥 PDF", pdf_b, f"{dt['nome']}.pdf", "application/pdf")
        c2.download_button("📝 Word", doc_b, f"{dt['nome']}.docx")
        email = c3.text_input("E-mail:")
        if c3.button("📧 Enviar Relatório ATM"):
            if email: # use a variável de email do seu código
                doc_rico_atm = gerar_docx(dt) # Chama a função rica
                if enviar_email_com_anexo(email, dt['nome'], doc_rico_atm):
                    st.success("E-mail enviado!")

# --- LÓGICA SISTEMA 2: CEFALEIAS ---
elif opcao == "2-Cefaleias (ATMPRO)":
    st.title("📘 PRONTUÁRIO DE CEFALEIAS - MÉTODO ATMPRO")
    
    if 'processado_cef' not in st.session_state: st.session_state.processado_cef = False

    with st.form("form_cefaleia"):
        st.subheader("IDENTIFICAÇÃO")
        c1, c2 = st.columns(2)
        nome_cef = c1.text_input("Nome")
        idade_cef = c2.number_input("Idade", 0)
        data_cef = c2.date_input("Data", value=datetime.now())

        st.error("🚨 TRIAGEM DE SEGURANÇA (RED FLAGS)")
        red_flags = st.multiselect("Sinais de Alerta (Marque se POSITIVO):", ["Thunderclap", "Início > 50 anos", "Febre/Rigidez", "Déficit Neurológico"])
        insuf_vasc = st.multiselect("Vascular (5D/3N):", ["Tontura", "Diplopia", "Disfagia"])

        st.subheader("CARACTERÍSTICAS DA DOR")
        queixa_cef = st.text_area("Queixa")
        padrao_cef = st.radio("Padrão:", ["Episódica", "Crônica"])
        frt_cef = st.radio("Teste FRT:", ["Negativo", "Positivo D", "Positivo E"])
        ccft_cef = st.number_input("CCFT (seg)", 0)
        ext_cef = st.number_input("Extensores (seg)", 0)
        
        diag_cef = st.multiselect("Diagnóstico:", ["Migrânea", "Tensional", "Cervicogênica"])
        noci_cef = st.radio("Nocicepção:", ["Periférico", "Central"])
        conduta_cef = st.text_area("Conduta")

        submit_cef = st.form_submit_button("PROCESSAR CEFALEIA")

    if submit_cef:
        st.session_state.processado_cef = True
        st.session_state.dados_cef = {
            "nome": nome_cef, "data": str(data_cef), "red_flags": red_flags,
            "insuf_vascular": insuf_vasc, "queixa": queixa_cef, "padrao": padrao_cef,
            "frt": frt_cef, "ccft": ccft_cef, "extensores": ext_cef,
            "diag": diag_cef, "noci": noci_cef, "conduta": conduta_cef
        }

    if st.session_state.get('processado_cef') and opcao == "2-Cefaleias (ATMPRO)":
        dc = st.session_state.dados_cef
        st.divider()
        if dc['red_flags'] or dc['insuf_vascular']:
            st.error("⚠️ SINAIS DE ALERTA DETECTADOS! Encaminhamento Urgente.")
        
        st.success(f"Relatório de {dc['nome']} Processado!")
        
        # 1. Criamos as colunas
        c1, c2, c3 = st.columns(3)
        
        # 2. Geramos os arquivos
        pdf_c = gerar_pdf_cefaleia(dc)
        doc_rico_cef = gerar_docx_cefaleia(dc) 

        # 3. Colocamos cada coisa no seu lugar
        with c1:
            st.download_button("📥 Baixar PDF", pdf_c, f"Cefaleia_{dc['nome']}.pdf", "application/pdf")
        
        with c2:
            # ESTA LINHA ESTAVA FALTANDO NO SEU CÓDIGO:
            st.download_button("📝 Baixar Word", doc_rico_cef, f"Cefaleia_{dc['nome']}.docx")
            
        with c3:
            email_cef = st.text_input("E-mail Destino:", key="email_cef_final")
            if st.button("📧 Enviar Relatório Cefaleia"):
                if email_cef:
                    with st.spinner("Enviando..."):
                        if enviar_email_com_anexo(email_cef, dc['nome'], doc_rico_cef):
                            st.success("E-mail enviado!")
                        else:
                            st.error("Erro no envio.")
# --- LÓGICA SISTEMA 3: DTM (DC/TMD + FONSECA) ---
elif opcao == "3-DTM (ATMPRO)":
    st.title("📘 PRONTUÁRIO DE DTM - MÉTODO ATMPRO")
    
    if 'processado_dtm' not in st.session_state: st.session_state.processado_dtm = False

    with st.form("form_dtm"):
        st.subheader("IDENTIFICAÇÃO")
        c1, c2 = st.columns(2)
        nome_dtm = c1.text_input("Nome do Paciente")
        data_dtm = c2.date_input("Data da Avaliação", value=datetime.now())
        queixa_dtm = st.text_area("Queixa Principal")

        # TRIAGEM DE SINTOMAS (30 DIAS)
        st.subheader("TRIAGEM DE SINTOMAS (Últimos 30 dias)")
        col_s1, col_s2 = st.columns(2)
        dor_dtm = col_s1.radio("Frequência da Dor:", ["Nenhuma", "Vai e vem", "Constante"])
        local_dor_dtm = col_s2.multiselect("Local da Dor:", ["Têmporas", "Mandíbula / Face", "Ouvido", "Pré-auricular"])
        
        c3, c4 = st.columns(2)
        rigidez = c3.radio("Rigidez Matinal na Mandíbula?", ["Não", "Sim"])
        travamento = c4.radio("Histórico de Travamento:", ["Nenhum", "Fechado (não abre)", "Aberto (não fecha)"])
        ruidos_relato = st.checkbox("Paciente relata ruídos (Estalos/Crepitação)?")

        # EXAME FÍSICO ARTICULAR (CINEMÁTICA)
        st.subheader("EXAME FÍSICO ARTICULAR")
        c5, c6 = st.columns(2)
        ab_ativa = c5.number_input("Abertura Ativa Sem Dor (mm)", 0.0)
        ab_passiva = c6.number_input("Abertura Máxima Assistida (mm)", 0.0)
        padrao_ab = st.radio("Padrão de Abertura:", ["Retilíneo (Normal)", "Desvio Corrigido (S ou C)", "Deflexão (Não corrige)"])

        # MAPA DE DOR À PALPAÇÃO
        st.subheader("MAPA DE DOR À PALPAÇÃO")
        musculos_dor = st.multiselect("Músculos Dolorosos:", ["Temporal Anterior", "Temporal Médio/Post", "Masseter Superficial", "Masseter Profundo", "Pterigóideo Lateral", "Pterigóideo Medial"])
        articular_dor = st.multiselect("Dor Articular:", ["Polo Lateral Direito", "Polo Lateral Esquerdo", "Retrodiscal Direito", "Retrodiscal Esquerdo"])

        # TESTES DIFERENCIAIS
        st.subheader("TESTES DIFERENCIAIS")
        teste_carga = st.radio("Teste de Carga (Mordida Unilateral):", ["Sem dor", "Dor Contralateral (Articular)", "Dor Ipsilateral (Muscular)"])
        triagem_cervical = st.multiselect("Achados Cervicais:", ["Dor suboccipitais", "Dor referida para face", "Limitação C1-C2"])

        # QUESTIONÁRIO DE FONSECA
        st.subheader("ÍNDICE ANAMNÉSICO DE FONSECA")
        st.info("Responda: Sim (10 pts), Às vezes (5 pts), Não (0 pts)")
        
        # Lista de perguntas do Fonseca
        perguntas = [
            "Dificuldade para abrir a boca?", "Dificuldade para movimentar para os lados?",
            "Cansaço ou dor muscular ao mastigar?", "Dores de cabeça com frequência?",
            "Dores na nuca ou torcicolo?", "Dor no ouvido ou ATM?",
            "Ruídos na ATM?", "Hábito de apertar/ranger dentes?",
            "Dentes não se encaixam bem?", "Você é uma pessoa tensa/nervosa?"
        ]
        
        soma_fonseca = 0
        for pergunta in perguntas:
            resp = st.select_slider(pergunta, options=["Não", "Às vezes", "Sim"], value="Não")
            if resp == "Sim": soma_fonseca += 10
            elif resp == "Às vezes": soma_fonseca += 5

        # CONCLUSÃO DIAGNÓSTICA (DC/TMD)
        st.subheader("CONCLUSÃO DIAGNÓSTICA")
        diag_musc = st.multiselect("Distúrbios Musculares:", ["Mialgia Local", "Dor Miofascial", "Dor Miofascial com Referência"])
        diag_art = st.multiselect("Distúrbios Articulares:", ["Artralgia", "Deslocamento de Disco com Redução", "Deslocamento de Disco sem Redução", "Doença Degenerativa"])
        
        submit_dtm = st.form_submit_button("PROCESSAR PRONTUÁRIO DTM")

# --- LÓGICA DE PROCESSAMENTO DTM ---
if 'submit_dtm' in locals() and submit_dtm:
    st.session_state.processado_dtm = True
    # CAPTURA INTEGRAL PARA O PDF
    st.session_state.dados_dtm = {
        "nome": nome_dtm,
        "data": str(data_dtm),
        "queixa": queixa_dtm,
        "dor_frequencia": dor_dtm,
        "locais_dor": local_dor_dtm,
        "rigidez": rigidez,
        "travamento": travamento,
        "ruidos": "Sim" if ruidos_relato else "Não",
        "ab_ativa": ab_ativa,
        "ab_passiva": ab_passiva,
        "padrao_ab": padrao_ab,
        "musculos_dor": musculos_dor,
        "articular_dor": articular_dor,
        "teste_carga": teste_carga,
        "triagem_cervical": triagem_cervical,
        "fonseca": soma_fonseca,
        "diag": diag_musc + diag_art
    }

if st.session_state.get('processado_dtm') and opcao == "3-DTM (ATMPRO)":
    d_dtm = st.session_state.dados_dtm
    st.divider()
    
    # Botão de Download do PDF de DTM
    #pdf_dtm_bytes = gerar_pdf_dtm(d_dtm)
    #st.download_button(
       # label="📥 Baixar PDF de DTM (Fonseca + DC/TMD)",
        #data=pdf_dtm_bytes,
       # file_name=f"DTM_{d_dtm['nome']}.pdf",
       # mime="application/pdf"
    #)
    
    # Classificação do Fonseca Automática
    if d_dtm['fonseca'] >= 70: classif_f = "DTM SEVERA"
    elif d_dtm['fonseca'] >= 45: classif_f = "DTM MODERADA"
    elif d_dtm['fonseca'] >= 20: classif_f = "DTM LEVE"
    else: classif_f = "SEM DTM"
    
    st.warning(f"Índice de Fonseca: {d_dtm['fonseca']} pontos - CLASSIFICAÇÃO: {classif_f}")
    
    # Alerta DC/TMD (Diferença > 5mm)
    if (d_dtm['ab_passiva'] - d_dtm['ab_ativa']) > 5:
        st.info("💡 Diferença > 5mm entre abertura ativa e passiva sugere restrição de origem Muscular (Soft End Feel).")

    st.success(f"Relatório de {d_dtm['nome']} gerado com sucesso.")
    # COLUNAS DE EXPORTAÇÃO (PDF, WORD, EMAIL)
    c1, c2, c3 = st.columns(3)
    pdf_dtm = gerar_pdf_dtm(d_dtm)
    doc_dtm = gerar_docx_dtm(d_dtm) 

    c1.download_button("📥 PDF DTM", pdf_dtm, f"DTM_{d_dtm['nome']}.pdf", "application/pdf")
    c2.download_button("📝 Word DTM", doc_dtm, f"DTM_{d_dtm['nome']}.docx")
    
    email_dtm = c3.text_input("E-mail do Paciente:", key="mail_dtm")
    if c3.button("📧 Enviar Relatório DTM"):
            if email_dtm:
                with st.spinner("Enviando..."):
                    # Chamando a função rica que acabamos de criar
                    doc_rico_dtm = gerar_docx_dtm(d_dtm) 
                    if enviar_email_com_anexo(email_dtm, d_dtm['nome'], doc_rico_dtm):
                        st.success("E-mail enviado!")
    # Aqui repetimos os botões de PDF/Word/Email específicos para DTM
# --- LÓGICA SISTEMA 4: ZUMBIDO SOMATOSSENSORIAL ---
elif opcao == "4-Zumbido (ATMPRO)":
    st.title("📘 PRONTUÁRIO DE ZUMBIDO - MÉTODO ATMPRO")
    
    if 'processado_zum' not in st.session_state: st.session_state.processado_zum = False

    with st.form("form_zumbido"):
        st.subheader("1. IDENTIFICAÇÃO E ANAMNESE")
        c1, c2 = st.columns(2)
        nome_zum = c1.text_input("Nome do Paciente")
        data_zum = c2.date_input("Data da Avaliação", value=datetime.now())
        
        lado_zum = st.radio("Lateralidade do Zumbido:", ["Ouvido Direito", "Ouvido Esquerdo", "Bilateral (mais à D)", "Bilateral (mais à E)", "Cabeça (central)"])
        tipo_som = st.multiselect("Tipo do Som:", ["Apito", "Cachoeira / Chiado", "Motor", "Pulsação", "Grilo"])

        # QUESTIONÁRIO THI SIMPLIFICADO
        st.subheader("2. IMPACTO DO ZUMBIDO (THI - Tinnitus Handicap Inventory)")
        st.info("Escore: Sim (4 pts), Às vezes (2 pts), Não (0 pts)")
        
        perguntas_thi = [
            "O zumbido dificulta sua concentração?",
            "O zumbido faz você se sentir desesperado?",
            "O zumbido interfere no seu sono?",
            "O zumbido faz você se sentir irritado com amigos/família?",
            "Sente que não tem controle sobre o zumbido?"
        ]
        
        soma_thi = 0
        for p in perguntas_thi:
            resp_thi = st.select_slider(p, options=["Não", "Às vezes", "Sim"], value="Não", key=p)
            if resp_thi == "Sim": soma_thi += 4
            elif resp_thi == "Às vezes": soma_thi += 2

        # TRIAGEM SOMATOSSENSORIAL (ESSENCIAL PARA FISIO)
        st.subheader("3. TRIAGEM SOMATOSSENSORIAL")
        st.write("O zumbido muda de volume ou frequência ao realizar:")
        
        c3, c4 = st.columns(2)
        mod_mandibular = c3.radio("Movimentos Mandibulares (Abertura/Protrusão)?", ["Não", "Sim"])
        mod_cervical = c4.radio("Movimentos Cervicais ou Postura?", ["Não", "Sim"])
        mod_toque = st.radio("Toque/Pressão em Pontos Gatilho (Masseter/Temporal/ECOM)?", ["Não", "Sim"])

        # EXAME FÍSICO E DIAGNÓSTICO
        st.subheader("4. EXAME FÍSICO E CONCLUSÃO")
        tensao_suboccipital = st.checkbox("Tensão em musculatura suboccipital detectada?")
        dtm_associada = st.checkbox("Paciente possui diagnóstico de DTM associado?")
        
        conduta_zum = st.text_area("Proposta Terapêutica (Ex: Terapia Manual, Dry Needling, Placa)")
        assin_zum = st.text_input("Assinatura Profissional")

        submit_zum = st.form_submit_button("PROCESSAR PRONTUÁRIO DE ZUMBIDO")

# --- LÓGICA DE PROCESSAMENTO ZUMBIDO ---
if 'submit_zum' in locals() and submit_zum:
    st.session_state.processado_zum = True
    st.session_state.dados_zum = {
        "nome": nome_zum,
        "data": str(data_zum),
        "lado": lado_zum,
        "tipo": tipo_som,
        "thi": soma_thi,
        "mod_mand": mod_mandibular,
        "mod_cerv": mod_cervical,
        "mod_toque": mod_toque,
        "conduta": conduta_zum,
        "assinatura": assin_zum
    }

if st.session_state.get('processado_zum') and opcao == "4-Zumbido (ATMPRO)":
    dz = st.session_state.dados_zum
    st.divider()
    
    # Critério de Zumbido Somatossensorial
    if dz['mod_mand'] == "Sim" or dz['mod_cerv'] == "Sim" or dz['mod_toque'] == "Sim":
        st.success("✅ Diagnóstico Compatível: ZUMBIDO SOMATOSSENSORIAL. Grande potencial de melhora com Fisioterapia.")
    else:
        st.warning("⚠️ Zumbido sem modulação somatossensorial aparente. Avaliação audiológica é prioritária.")

    st.info(f"Escore THI (Amostra): {dz['thi']} pontos.")
    
    # 2. COLUNAS DE EXPORTAÇÃO (PDF, WORD, EMAIL)
    c1, c2, c3 = st.columns(3)
    
    # Gerando os arquivos binários
    pdf_zum = gerar_pdf_zumbido(dz)
    doc_zum = gerar_docx_zumbido(dz) 

    # Botão PDF
    c1.download_button("📥 PDF Zumbido", pdf_zum, f"Zumbido_{dz['nome']}.pdf", "application/pdf")
    
    # Botão WORD
    c2.download_button("📝 Word Zumbido", doc_zum, f"Zumbido_{dz['nome']}.docx")
    
    # Campo de E-mail e Botão de Envio
    # Mude de "mail_zum" para "email_final_zumbido"
    email_zum = c3.text_input("E-mail do Paciente (Zumbido):", key="email_final_zumbido")
    if c3.button("📧 Enviar Relatório Zumbido"):
        if email_zum:
            with st.spinner("Enviando..."):
                # AQUI ESTÁ A MUDANÇA: Chamando a função rica de Zumbido
                doc_rico_zum = gerar_docx_zumbido(dz) 
                if enviar_email_com_anexo(email_zum, dz['nome'], doc_rico_zum):
                    st.success("E-mail enviado com sucesso!")
                else: 
                    st.error("Erro no envio.")