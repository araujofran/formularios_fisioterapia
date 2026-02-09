import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

def enviar_email_com_anexo(destinatario, nome_paciente, conteudo_word):
    # --- CONFIGURAÇÕES DO SERVIDOR ---
    meu_email = "teologandofacil@gmail.com"  # <--- SEU GMAIL AQUI
    minha_senha = "akkd wceq xrrv zkpx" # <--- SUA SENHA DE APP DE 16 DIGITOS AQUI
    
    # Criando o objeto da mensagem
    msg = MIMEMultipart()
    msg['From'] = meu_email
    msg['To'] = destinatario
    msg['Subject'] = f"Prontuário ATMPRO - {nome_paciente}"

    # Corpo do e-mail
    corpo = f"""
    Olá,
    
    Segue em anexo o relatório da Avaliação ATM realizado em {nome_paciente}.
    
    Atenciosamente,
    Equipe ATMPRO
    """
    msg.attach(MIMEText(corpo, 'plain'))

    # ANEXANDO O ARQUIVO WORD (.docx)
    part = MIMEBase('application', 'octet-stream')
    part.set_payload(conteudo_word)
    encoders.encode_base64(part)
    part.add_header('Content-Disposition', f"attachment; filename= Avaliacao_{nome_paciente}.docx")
    msg.attach(part)

    # ENVIO REAL VIA SERVIDOR GMAIL
    try:
        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls() # Protocolo de Segurança
        server.login(meu_email, minha_senha)
        text = msg.as_string()
        server.sendmail(meu_email, destinatario, text)
        server.quit()
        return True
    except Exception as e:
        print(f"Erro ao enviar e-mail: {e}")
        return False