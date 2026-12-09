# -*- coding: utf-8 -*-
"""CM API - approval gate, original generator and temporary download links."""
import base64
import os
import secrets
import threading
import time
import uuid
from datetime import datetime
from pathlib import Path
from typing import Literal, Optional

from fastapi import FastAPI, HTTPException, Header, Response, Request
from fastapi.responses import FileResponse, JSONResponse
from fastapi.exceptions import RequestValidationError
from pydantic import BaseModel, ConfigDict, Field, StrictBool, ValidationError, model_validator
from cm_filler import preencher_docx_from_payload, TODOS_SETORES_MODELO

API_KEY = os.getenv("CM_API_KEY", "").strip()
TEMPLATE_PATH = Path(os.getenv("CM_TEMPLATE_PATH", "/app/templates/Anexo 01 POP-NO-GQ-165_Rev13.docx"))
DOWNLOAD_DIR = Path(os.getenv("CM_DOWNLOAD_DIR", "/app/downloads"))
DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
TTL_SECONDS = 900
DOWNLOAD_TOKENS = {}
TOKEN_LOCK = threading.Lock()
DOCX_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
app = FastAPI(title="ADV CM Filler API", version="1.4.0")

@app.exception_handler(RequestValidationError)
async def invalid_request(request, exc):
    # Avoid echoing raw payload values in validation errors.
    return JSONResponse(status_code=422, content={"detail": "Campos obrigatorios ou valores invalidos."})

class CMPayload(BaseModel):
    model_config = ConfigDict(extra="forbid", str_strip_whitespace=True)
    aprovado_pelo_usuario: StrictBool
    numero_cm: str = Field(min_length=1)
    data: str = Field(min_length=1)
    solicitante: str = Field(min_length=1)
    departamento: str = Field(min_length=1)
    titulo_mudanca: str = Field(min_length=1)
    caracter_mudanca: Literal["Temporária", "Definitiva"]
    retorno_mudanca_temp: Optional[str] = None
    situacao_atual: str = Field(min_length=1)
    alteracao_proposta: str = Field(min_length=1)
    justificativa_mudanca: str = Field(min_length=1)
    descricoes_itens: list[str] = Field(min_length=1)
    numeros_correspondentes: list[str] = Field(min_length=1)
    abrangencia: str = Field(min_length=1)
    abrangencia_opcoes: list[str] = Field(min_length=1)
    mudanca_refere_se: list[str] = Field(min_length=1)
    mudanca_detalhes: Optional[str] = None
    impactos: list[str] = Field(default_factory=list)
    impactos_detalhes: Optional[str] = None
    classificacao: Literal["CRÍTICA", "MAIOR", "MENOR"]
    justificativa_classificacao: str = Field(min_length=1)
    anexos_aplicaveis: list[str] = Field(default_factory=list)
    anexos_numeros: list[str] = Field(default_factory=list)
    departamentos_pertinentes: list[str] = Field(default_factory=list)
    treinamento_necessario: StrictBool
    justificativa_treinamento: str = Field(min_length=1)
    treinamento_executado: Optional[StrictBool] = None
    numero_treinamento: Optional[str] = None
    plano_implementacao: list[str] = Field(min_length=1)
    voe_criterios: str = Field(min_length=1)
    voe_periodo: str = Field(min_length=1)
    voe_responsavel: str = Field(min_length=1)
    voe_resultados_esperados: str = Field(min_length=1)
    observacoes_finais: Optional[str] = None

    @model_validator(mode="after")
    def check_fields(self):
        if len(self.descricoes_itens) != len(self.numeros_correspondentes):
            raise ValueError("Descricoes e codigos devem ter a mesma quantidade.")
        if any(not x.strip() or "\n" in x or "\r" in x for x in self.descricoes_itens + self.numeros_correspondentes):
            raise ValueError("Um item ou codigo por elemento.")
        if not any(_valid_date(self.data, fmt) for fmt in ("%d/%m/%Y", "%Y-%m-%d")):
            raise ValueError("Data invalida.")
        if self.caracter_mudanca == "Temporária" and not self.retorno_mudanca_temp:
            raise ValueError("Retorno obrigatorio para mudanca temporaria.")
        if self.caracter_mudanca == "Definitiva" and self.retorno_mudanca_temp:
            raise ValueError("Retorno nao aplicavel a mudanca definitiva.")
        if self.treinamento_executado is True and (not self.treinamento_necessario or not self.numero_treinamento):
            raise ValueError("Treinamento executado exige necessidade e registro comprovado.")
        if self.numero_treinamento and self.treinamento_executado is not True:
            raise ValueError("Nao informar registro de treinamento nao executado.")
        if self.observacoes_finais:
            raise ValueError("Secao 7 reservada.")
        if self.classificacao in ("CRÍTICA", "MAIOR") and "Análise de Risco" not in self.anexos_aplicaveis:
            raise ValueError("Analise de risco formal obrigatoria.")
        return self

def _valid_date(value, fmt):
    try:
        datetime.strptime(value, fmt)
        return True
    except ValueError:
        return False

def _check_api_key(x_api_key):
    if not API_KEY:
        raise HTTPException(503, "CM_API_KEY nao configurada.")
    if not secrets.compare_digest((x_api_key or "").encode("utf-8"), API_KEY.encode("utf-8")):
        raise HTTPException(401, "API key invalida.")

def gerar(payload):
    if payload.aprovado_pelo_usuario is not True:
        raise HTTPException(409, "Geracao bloqueada: racional final nao aprovado.")
    if not TEMPLATE_PATH.is_file():
        raise HTTPException(500, "Modelo oficial indisponivel.")
    try:
        return preencher_docx_from_payload(str(TEMPLATE_PATH), payload.model_dump())
    except Exception:
        # Never log payload, document contents, exception details or credentials.
        raise HTTPException(422, "Falha na conferencia dos campos do modelo oficial.") from None

def purge():
    now = time.monotonic()
    for token, (path, expiry) in list(DOWNLOAD_TOKENS.items()):
        if expiry <= now:
            DOWNLOAD_TOKENS.pop(token, None)
            path.unlink(missing_ok=True)

def gerar_link(request, payload):
    data = gerar(payload)
    filename = "FORMULARIO_CM_PREENCHIDO_" + uuid.uuid4().hex + ".docx"
    path = DOWNLOAD_DIR / filename
    token = secrets.token_urlsafe(32)
    with TOKEN_LOCK:
        purge()
        path.write_bytes(data)
        DOWNLOAD_TOKENS[token] = (path, time.monotonic() + TTL_SECONDS)
    url = str(request.url_for("download_file", token=token))
    return {"status": "success", "filename": filename, "fileUrl": url, "download_url": url, "expires_in": TTL_SECONDS}

@app.get("/health")
def health():
    return {"status": "ok", "template_found": TEMPLATE_PATH.is_file(), "api_key_configured": bool(API_KEY), "version": "1.4.0", "mcp": True}

@app.post("/fill")
def fill(payload: CMPayload, x_api_key: Optional[str] = Header(default=None)):
    _check_api_key(x_api_key)
    return Response(gerar(payload), media_type=DOCX_TYPE, headers={"Content-Disposition": 'attachment; filename="FORMULARIO_CM_PREENCHIDO.docx"', "Cache-Control": "no-store"})

@app.post("/fill_b64")
def fill_b64(payload: CMPayload, x_api_key: Optional[str] = Header(default=None)):
    _check_api_key(x_api_key)
    return {"filename": "FORMULARIO_CM_PREENCHIDO.docx", "filedata": base64.b64encode(gerar(payload)).decode("ascii")}

@app.post("/fill_url")
def fill_url(request: Request, payload: CMPayload, x_api_key: Optional[str] = Header(default=None)):
    _check_api_key(x_api_key)
    return gerar_link(request, payload)

@app.get("/downloads/{token}", name="download_file")
def download_file(token: str):
    with TOKEN_LOCK:
        purge()
        entry = DOWNLOAD_TOKENS.get(token)
        if entry is None or not entry[0].is_file():
            raise HTTPException(404, "Link invalido ou expirado.")
        path = entry[0]
    return FileResponse(path, media_type=DOCX_TYPE, filename=path.name, headers={"Cache-Control": "no-store", "Referrer-Policy": "no-referrer"})

# Stateless Streamable HTTP MCP, JSON response; authentication on every request.
@app.post("/mcp")
async def mcp(request: Request, x_api_key: Optional[str] = Header(default=None)):
    _check_api_key(x_api_key)
    origin = request.headers.get("origin")
    if origin and origin not in ("https://chatgpt.com", "https://chat.openai.com"):
        raise HTTPException(403, "Origin invalida.")
    try:
        body = await request.json()
    except Exception:
        return JSONResponse({"jsonrpc":"2.0","id":None,"error":{"code":-32700,"message":"Parse error"}})
    if not isinstance(body, dict) or body.get("jsonrpc") != "2.0" or not isinstance(body.get("method"), str) or ("params" in body and not isinstance(body["params"], dict)):
        return JSONResponse({"jsonrpc":"2.0","id":None,"error":{"code":-32600,"message":"Invalid request"}})
    method, ident = body.get("method"), body.get("id")
    if "id" not in body:
        return Response(status_code=202)
    def rpc(result=None, error=None):
        return {"jsonrpc":"2.0","id":ident, **({"error":error} if error else {"result":result})}
    if method == "initialize":
        requested = (body.get("params") or {}).get("protocolVersion")
        version = requested if requested in ("2025-03-26", "2025-06-18", "2025-11-25") else "2025-06-18"
        return rpc({"protocolVersion":version,"capabilities":{"tools":{"listChanged":False}},"serverInfo":{"name":"adv-cm","version":"1.4.0"}})
    if method == "ping":
        return rpc({})
    if method == "tools/list":
        return rpc({"tools":[{"name":"preencher_cm","description":"Gerar Anexo 01 CM somente apos aprovacao expressa do racional final pelo usuario. Nao aprova o CM.","inputSchema":CMPayload.model_json_schema(),"annotations":{"readOnlyHint":False,"destructiveHint":False,"idempotentHint":False,"openWorldHint":False}}]})
    if method == "tools/call":
        params = body.get("params") or {}
        if params.get("name") != "preencher_cm":
            return rpc(error={"code":-32602,"message":"Unknown tool"})
        try:
            result = gerar_link(request, CMPayload.model_validate(params.get("arguments", {})))
            import json
            return rpc({"content":[{"type":"text","text":json.dumps(result,ensure_ascii=False)}],"isError":False})
        except (ValidationError, HTTPException):
            return rpc({"content":[{"type":"text","text":"Geracao bloqueada: confira aprovacao e campos obrigatorios."}],"isError":True})
    return rpc(error={"code":-32601,"message":"Method not found"})
