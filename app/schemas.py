# app/schemas.py
from pydantic import BaseModel, Field
from typing import Optional, List
from datetime import date

class AvaliacaoATM(BaseModel):
    # Identificação
    nome_paciente: str
    data_nascimento: date
    sexo: str
    profissao: str
    queixa_principal: str
    
    # Medidas Fisiológicas
    abertura_bucal: float = Field(..., gt=0, description="Medida em mm")
    lat_direita: float
    lat_esquerda: float
    
    # Checkbox e Listas
    historico: List[str] = [] # Dor orofacial, Bruxismo, etc.
    padrao_mastigacao: str # Unilateral, Bilateral
    
    # Diagnóstico Fisioterapêutico (Obrigatório)
    diagnostico_final: str