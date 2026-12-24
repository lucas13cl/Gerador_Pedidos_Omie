import json
import time
from typing import Literal
from pydantic import BaseModel, Field
from google import genai
from google.genai import types
from google.genai.errors import ServerError


class ItemFoto(BaseModel):
    cod_euro: str = Field(description="Código numérico na coluna COD EURO")
    produto: str = Field(description="Descrição do produto na coluna PRODUTO")
    quantidade: float = Field(description="Quantidade numérica impressa na coluna da loja")
    status: Literal["SEPARADO", "FALTA", "DUVIDOSO"] = Field(
        description="SEPARADO se houver traço, risco ou OK; FALTA se houver letra F; DUVIDOSO se estiver rasurado ou ilegível"
    )


class FolhaSeparacao(BaseModel):
    loja: str = Field(description="Nome da loja no cabeçalho da coluna da direita (ex: FERREIRA COSTA, JAM, PLAZA, PATTEO, ST JOANA 2, SANTA JOANA D, NOVO MERCATTO)")
    cnpj: str = Field(default="", description="CNPJ impresso no topo direito da folha, se visível")
    rota: str = Field(default="", description="Dia da rota impresso no topo direito (ex: QUARTA, QUINTA, SEXTA)")
    itens: list[ItemFoto]


PROMPT_LEITURA = """
Você está lendo uma folha de separação de produtos SECOS (Eurobrasil).
A tabela tem as colunas: COD EURO | PRODUTO | <NOME DA LOJA>.
No canto superior direito aparecem: condição de pagamento, dia da rota (QUARTA/QUINTA/SEXTA), código do cliente, CNPJ e nome da loja.

Regras para classificar cada linha na coluna da loja (ao lado da quantidade):
- Traço (/ ou \\ ou -), risco ou a palavra "OK" manuscritos -> status = "SEPARADO"
- Letra "F" manuscrita -> status = "FALTA"
- Marcação rasurada, mista (F + traço) ou ilegível -> status = "DUVIDOSO"

Extraia TODAS as linhas da tabela com precisão. Retorne apenas o JSON conforme o schema.
"""

MODELOS_PRIORIDADE = ["gemini-2.5-flash", "gemini-3.5-flash-lite"]


def ler_foto_separacao(imagem_bytes: bytes, mime_type: str, api_key: str) -> dict:
    client = genai.Client(api_key=api_key)
    ultimo_erro = None

    for modelo in MODELOS_PRIORIDADE:
        for tentativa in range(1, 5):
            try:
                resposta = client.models.generate_content(
                    model=modelo,
                    contents=[
                        types.Part.from_bytes(data=imagem_bytes, mime_type=mime_type),
                        PROMPT_LEITURA,
                    ],
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=FolhaSeparacao,
                        temperature=0.0,
                    ),
                )
                return json.loads(resposta.text)
            except ServerError as e:
                ultimo_erro = e
                if e.code == 503 and tentativa < 4:
                    time.sleep(2 * tentativa)
                    continue
                break

    raise ultimo_erro