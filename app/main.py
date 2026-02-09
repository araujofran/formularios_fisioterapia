from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field
from typing import List, Optional
from datetime import date

app = FastAPI(title="ATMPro - Sistema de Avaliação ATM")

# --- MODELO DE DADOS (SCHEMA) ---
class AvaliacaoATM(BaseModel):
    nome: str
    data_nascimento: date
    sexo: str
    queixa_principal: str
    fisioterapeuta: str
    crefito: str
    
    # Medidas
    abertura_bucal_mm: float = Field(..., example=45.0)
    lateralizacao_direita_mm: float
    lateralizacao_esquerda_mm: float
    
    # Condições (Checklists)
    historia_clinica: List[str] = []
    habitos_parafuncionais: List[str] = []
    achados_articulares: List[str] = [] # DDCR, DDSR, etc.
    
    # Diagnóstico Manual (Texto livre)
    diagnostico_fisioterapeutico: str

# --- LÓGICA DE NEGÓCIO (O MOTOR DO SISTEMA) ---
def processar_diagnostico_automatico(dados: AvaliacaoATM):
    alertas = []
    
    # Lógica de Abertura Bucal
    if dados.abertura_bucal_mm < 25:
        classificacao_abertura = "Redução Severa (Sugere bloqueio ou tensão grave)"
    elif 25 <= dados.abertura_bucal_mm < 40:
        classificacao_abertura = "Redução Moderada/Leve"
    else:
        classificacao_abertura = "Dentro do padrão fisiológico (40-50mm)"
        
    # Lógica de Lateralização (Simetria)
    dif = abs(dados.lateralizacao_direita_mm - dados.lateralizacao_esquerda_mm)
    simetria = "Assimétrica" if dif > 2 else "Simétrica"
    
    return {
        "classificacao_abertura": classificacao_abertura,
        "simetria_mandibular": simetria,
        "alerta_clinico": "Possível hipomobilidade detectada" if dif > 2 or dados.abertura_bucal_mm < 35 else "Padrão dentro da normalidade"
    }

# --- ENDPOINT (API) ---
@app.post("/processar-avaliacao")
async def criar_avaliacao(dados: AvaliacaoATM):
    try:
        # 1. Processa a lógica automática
        analise = processar_diagnostico_automatico(dados)
        
        # 2. Retorna para o Frontend exibir na tela
        return {
            "status": "sucesso",
            "paciente": dados.nome,
            "analise_automatica": analise,
            "mensagem": "Dados processados com sucesso! Relatórios prontos para download."
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)