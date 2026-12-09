"""Smoke test of existing Render service. Uses configured CI secret only; never prints it or download URLs."""
import os
import time
import sys
from pathlib import Path
import httpx

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_cm import PAYLOAD, Regression

BASE = "https://adv-cm-api-1-vswc.onrender.com"
KEY = os.getenv("CM_REMOTE_API_KEY", "")
client = httpx.Client(timeout=15, follow_redirects=False)

def require(value, msg):
    if not value:
        raise RuntimeError(msg)

for attempt in range(24):
    try:
        r = client.get(BASE + "/health")
        if r.status_code == 200 and r.json().get("version") == "1.4.0":
            break
    except (httpx.HTTPError, ValueError):
        pass
    time.sleep(10)
else:
    raise RuntimeError("Render health: version 1.4.0 not available.")
health = r.json()
require(health.get("template_found") and health.get("api_key_configured"), "Render template or key configuration missing.")
print("PASS: deployed version, official template and key configuration.")
require(client.post(BASE + "/fill_url", json=PAYLOAD).status_code == 401, "Unauthenticated generation not rejected.")
require(client.post(BASE + "/mcp", json={"jsonrpc":"2.0","id":1,"method":"tools/list"}).status_code == 401, "Unauthenticated MCP not rejected.")
require(client.get(BASE + "/downloads/invalid-token").status_code == 404, "Invalid download token not rejected.")
print("PASS: public negative tests.")
if not KEY:
    print("BLOCKED: GitHub Actions secret CM_API_KEY is not configured. Authenticated remote generation not verified.")
    sys.exit(2)
headers = {"x-api-key": KEY}
require(client.post(BASE + "/fill_url", json={**PAYLOAD,"aprovado_pelo_usuario":False}, headers=headers).status_code == 409, "Approval gate or remote key failed.")
def rpc(method, params):
    response = client.post(BASE + "/mcp", json={"jsonrpc":"2.0","id":1,"method":method,"params":params}, headers=headers)
    require(response.status_code == 200, "Authenticated MCP HTTP error.")
    result = response.json()
    require("result" in result, "MCP protocol error.")
    return result["result"]
require(rpc("initialize", {"protocolVersion":"2025-06-18"})["protocolVersion"] == "2025-06-18", "MCP initialization failed.")
require(rpc("tools/list", {})["tools"][0]["name"] == "preencher_cm", "MCP discovery failed.")
require(rpc("tools/call", {"name":"preencher_cm","arguments":{**PAYLOAD,"aprovado_pelo_usuario":False}})["isError"], "MCP approval gate failed.")
cases = [PAYLOAD, {**PAYLOAD,"classificacao":"MAIOR","anexos_aplicaveis":["Análise de Risco"],"caracter_mudanca":"Temporária","retorno_mudanca_temp":"Apos testes; retornar a revisao original."}, {**PAYLOAD,"classificacao":"CRÍTICA","anexos_aplicaveis":["Análise de Risco","MIR","PATE"],"mudanca_refere_se":["Produto"],"impactos":["Validação","BPF"]}]
import json
for i,p in enumerate(cases,1):
    result=rpc("tools/call",{"name":"preencher_cm","arguments":p})
    require(not result.get("isError"), "Authenticated MCP generation failed.")
    output=json.loads(result["content"][0]["text"])
    url=output["fileUrl"]
    require(url.startswith(BASE+"/downloads/"), "Unexpected download origin.")
    response=client.get(url)
    require(response.status_code==200,"Remote download failed.")
    Regression().assert_document(response.content,p)
    print(f"PASS: remote synthetic case {i} - {p['classificacao']}, DOCX checked.")
print("PASS: authenticated Render MCP and download smoke test.")
