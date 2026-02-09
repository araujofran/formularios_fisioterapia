```markdown
# 🦷 ATMPro System - Gestão Clínica Integrada

![Status](https://img.shields.io/badge/Status-Em%20Desenvolvimento-green)
![Python](https://img.shields.io/badge/Python-3.9+-blue)
![Streamlit](https://img.shields.io/badge/Streamlit-1.20+-red)

O **ATMPro System** é uma plataforma especializada para fisioterapeutas, focada na avaliação e diagnóstico de desordens da ATM, Cefaleias, DTM e Zumbido Somatossensorial. Desenvolvido para transformar avaliações complexas em relatórios clínicos digitais de alta precisão.

## 🛠️ Funcionalidades Principais

O sistema é dividido em 4 módulos fundamentais baseados no **Método ATMPRO**:

1.  **Avaliação ATM:** Exame cinemático completo (Abertura, Lateralização, Mastigação).
2.  **Cefaleias:** Triagem rigorosa de Red Flags (Sinais de Alerta) e testes cervicais funcionais.
3.  **DTM (DC/TMD):** Diagnóstico diferencial com cálculo automático do **Índice de Fonseca**.
4.  **Zumbido Somatossensorial:** Mapeamento de modulação e escore **THI (Tinnitus Handicap Inventory)**.

## 📄 Exportação de Documentos "Ricos"

O sistema gera automaticamente documentos personalizados para cada paciente:
- **PDF Clínico:** Relatório fixo para prontuário e prontuário médico.
- **Word (.docx):** Documento editável com formatação profissional (negritos, tabelas e seções).
- **Envio de E-mail:** Integração direta para enviar os relatórios ao paciente ou médicos parceiros.

## 💻 Tecnologias Utilizadas

- [Python](https://www.python.org/) - Linguagem base.
- [Streamlit](https://streamlit.io/) - Interface do usuário.
- [FPDF2](https://pyfpdf.github.io/fpdf2/) - Geração de PDFs.
- [Python-Docx](https://python-docx.readthedocs.io/) - Manipulação de arquivos Word.
- [SMTPLIB](https://docs.python.org/3/library/smtplib.html) - Serviço de disparos de e-mail.

## 🔧 Como Rodar o Projeto Localmente

1. Clone o repositório:
   ```bash
   git clone [https://github.com/SEU_USUARIO/atmpro-system.git](https://github.com/SEU_USUARIO/atmpro-system.git)

```

2. Instale as dependências:
```bash
pip install -r requirements.txt

```


3. Execute o App:
```bash
streamlit run web/interface.py

```



## 🔒 Segurança e Ética

Este sistema foi projetado para uso profissional, respeitando a privacidade dos dados e seguindo critérios clínicos reconhecidos internacionalmente (DC/TMD).

---

**Desenvolvido por Francisco Ferreira -Desenvolvedor Back End Python and Java**

```
