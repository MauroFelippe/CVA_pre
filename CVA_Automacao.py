from openpyxl import load_workbook
from collections import defaultdict

arquivo1_path = r"V:\GTC\Mauro\CVA\CVA Preliminar.xlsx"
arquivo2_path = r"V:\GTC\Mauro\CVA\Razão - Compra de energia - parcial.XLSX"
gerar_log = False  # Altere para True se quiser o log

log_linhas = []

# === NOMES QUE DEVEM TER O ÚLTIMO DÍGITO REMOVIDO DO NÚMERO DA FATURA ===
agrupamentos_truncar_fatura = {
    "THYSSENKRUPP",
    "COPEL",
    "ELETROSUL CENTRAIS ELÉTRICAS S.A.",
    "COPEL GET - BAIXO IGUAÇU"
}

# === ABRE OS ARQUIVOS ===
wb1 = load_workbook(arquivo1_path)
wb2 = load_workbook(arquivo2_path)
ws1 = wb1.active
ws2 = wb2.active

# === AGRUPA ARQUIVO 1: (Número da Fatura, CCEE) COM TRATAMENTO PARA "CANDEIAS" E EXCLUINDO "ICMS" ===
grupo_arquivo1_temp = defaultdict(list)
candeias_grupos = defaultdict(list)

for row in range(2, ws1.max_row + 1):
    agrupamento = ws1.cell(row=row, column=3).value      # Coluna C - Agrupamento
    num_fatura = ws1.cell(row=row, column=9).value       # Coluna I
    ccee = ws1.cell(row=row, column=12).value            # Coluna L
    valor = ws1.cell(row=row, column=7).value            # Coluna G
    obs = ws1.cell(row=row, column=11).value             # Coluna K (OBS:)

    if obs and "ICMS" in str(obs).upper():
        continue

    agrupamento_normalizado = str(agrupamento).strip().upper() if agrupamento else ""

    # Aplica regra para truncar último dígito do número da fatura
    if agrupamento_normalizado in agrupamentos_truncar_fatura:
        if num_fatura:
            num_fatura_str = str(num_fatura).strip()
            if num_fatura_str.isdigit() and len(num_fatura_str) > 1:
                num_fatura = num_fatura_str[:-1]

    if agrupamento_normalizado == "CANDEIAS":
        if num_fatura and ccee and valor is not None:
            candeias_grupos[str(num_fatura).strip()].append((row, str(ccee).strip(), float(valor)))
    else:
        if num_fatura and ccee and valor is not None:
            chave = (str(num_fatura).strip(), str(ccee).strip())
            grupo_arquivo1_temp[chave].append((row, float(valor)))

# Junta os dados de CANDEIAS com múltiplos CCEE por fatura
for fatura, dados in candeias_grupos.items():
    ccees_unicos = sorted(set(ccee for _, ccee, _ in dados))
    chave = (fatura, "*".join(ccees_unicos))
    grupo_arquivo1_temp[chave].extend((row, valor) for row, _, valor in dados)

grupo_arquivo1 = dict(grupo_arquivo1_temp)

# === AGRUPA ARQUIVO 2: (Nota Fiscal, Código CCEE) COM NORMALIZAÇÃO ===
grupo_arquivo2 = {}
for row in range(2, ws2.max_row + 1):
    nota_fiscal = ws2.cell(row=row, column=13).value   # Coluna M
    ccee = ws2.cell(row=row, column=14).value          # Coluna N
    valor = ws2.cell(row=row, column=8).value          # Coluna H

    if nota_fiscal and ccee and valor is not None:
        nota_fiscal_str = str(nota_fiscal).strip()
        ccee_str = str(ccee).strip()

        # Normaliza: se for 24781*24781*24781, vira 24781
        partes = ccee_str.split("*")
        if all(p == partes[0] for p in partes):
            ccee_normalizado = partes[0]
        else:
            ccee_normalizado = ccee_str  # Mantém como está

        chave = (nota_fiscal_str, ccee_normalizado)
        grupo_arquivo2.setdefault(chave, []).append((row, float(valor)))

# === COMPARAÇÃO COM SOMA E TOLERÂNCIA ===
for chave in grupo_arquivo1:
    if chave in grupo_arquivo2:
        linhas1 = grupo_arquivo1[chave]
        linhas2 = grupo_arquivo2[chave]

        soma1 = sum(v for _, v in linhas1)
        soma2 = sum(v for _, v in linhas2)

        if abs(soma1 - soma2) < 0.50:  # Tolerância
            for row1, _ in linhas1:
                ws1.cell(row=row1, column=16, value="SIM")  # Coluna P
            for row2, _ in linhas2:
                ws2.cell(row=row2, column=15, value="SIM")  # Coluna O

            if gerar_log:
                log_linhas.append(f"[OK] {chave} | Soma1: {soma1:.2f} == Soma2: {soma2:.2f}")
        else:
            if gerar_log:
                log_linhas.append(f"[FALHA] {chave} | Soma1: {soma1:.2f} != Soma2: {soma2:.2f}")
    else:
        if gerar_log:
            log_linhas.append(f"[NÃO ENCONTRADO] {chave} ausente no arquivo 2")

# === SALVA RESULTADOS ===
wb1.save(arquivo1_path)
wb2.save(arquivo2_path)

if gerar_log:
    with open("log_validacao.txt", "w", encoding="utf-8") as log_file:
        log_file.write("\n".join(log_linhas))

print("✅ Processo finalizado. Arquivos salvos.")
if gerar_log:
    print("📝 Log salvo como log_validacao.txt.")
