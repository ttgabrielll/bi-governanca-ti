"""Gera a base Excel 100% fictícia usada pelo painel. Uso: python scripts/gerar_dados_ficticios.py"""
import random
from datetime import date, timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

random.seed(2026)
SAIDA = Path(__file__).resolve().parent.parent / "dados" / "Ativos_TI_ficticio.xlsx"
EMPRESAS = ["Empresa Alfa", "Empresa Beta", "Empresa Gama"]
UNIDADES = ["Unidade Centro", "Unidade Norte", "Unidade Sul", "Unidade Leste", "Unidade Oeste"]
SETORES = {
    "Administrativo": ["Assistente Administrativo", "Analista Administrativo"],
    "Comercial": ["Vendedor", "Analista Comercial"],
    "Financeiro": ["Analista Financeiro", "Assistente Fiscal"],
    "Logística": ["Conferente", "Analista de Logística"],
    "Operações": ["Operador", "Supervisor de Operações"],
    "Recursos Humanos": ["Analista de RH", "Assistente de RH"],
    "Tecnologia": ["Analista de Suporte", "Desenvolvedor"],
}
NOMES = ("Alice Bruno Carla Diego Elisa Fábio Giovana Heitor Íris Jonas Karen Leonardo Marina Nicolas Olívia "
         "Pedro Quésia Rafael Sabrina Tiago Úrsula Vitor Wesley Yasmin").split()
SOBRENOMES = "Almeida Barros Cardoso Dias Esteves Farias Gomes Holanda Lacerda Moraes".split()
OPERADORAS = ["Operadora A", "Operadora B", "Operadora C"]
NL = "Não levantado"
OFFICE = {"Microsoft 365 Business Standard": 70, "Office 365 E1": 50, "Office 365 E3": 130, "Microsoft 365 F1": 15}
PBI = {"Power BI Pro": 60, "Power BI Premium Per User": 120}
HOJE = date(2026, 12, 1)

wb = Workbook()
wb.remove(wb.active)


def aba(nome, cabecalho, linhas):
    ws = wb.create_sheet(nome)
    ws.append(cabecalho)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="123A63")
    for linha in linhas:
        ws.append(linha)
    ws.freeze_panes = "A2"
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(38, max(len(str(c.value or "")) for c in col) + 2)


def iso(dias):
    return (HOJE - timedelta(days=random.randint(0, dias))).isoformat()


combinacoes = [f"{n} {s}" for n in NOMES for s in SOBRENOMES]
random.shuffle(combinacoes)
perfil, licencas, aparelhos, pessoas = [], [], [], []
for i, nome in enumerate(combinacoes[:180], 1):
    cid = f"COL-{i:04d}"
    setor = random.choice(list(SETORES))
    cargo = random.choice(SETORES[setor])
    empresa = random.choices(EMPRESAS, [5, 3, 2])[0]
    unidade = random.choice(UNIDADES)
    pessoas.append((nome, cargo, setor, unidade, empresa))
    tipo = random.choices(["Notebook", "Desktop", NL], [6, 3, 1])[0]
    tem_pc = tipo != NL
    mon2 = tem_pc and random.random() < .35
    fio = random.choice(["Com fio", "Sem fio"]) if tem_pc else NL
    cel = random.random() < .3
    linha = cel and random.random() < .85
    office = random.choices(list(OFFICE), [6, 3, 1, 1])[0]
    pbi = random.choices([None, *PBI], [80, 17, 3])[0]
    sap = random.random() < .35
    usuario = f"USR{i:04d}" if sap else NL
    email = f"usuario{i:04d}@exemplo.com"
    logon = iso(150) if sap else NL
    op = random.choice(OPERADORAS)
    numero = f"(00) 90000-{i:04d}"
    dados = random.choice(["3 GB", "5 GB", "12 GB"])
    marca = random.choice(["Marca X", "Marca Y"])
    perfil.append([
        cid, nome, cargo, setor, unidade, empresa, f"PC-{i:04d}" if tem_pc else NL, tipo,
        f"{tipo} modelo {random.choice('ABC')}" if tem_pc else NL,
        {"Notebook": 4200, "Desktop": 2900}.get(tipo),
        "Sim" if tem_pc else NL, "Monitor 21,5 pol." if tem_pc else NL,
        "Sim" if mon2 else "Não", "Monitor 19 pol." if mon2 else "Não possui",
        (600 + 450 * mon2) if tem_pc else None,
        fio, "Mouse padrão" if tem_pc else NL, fio, "Teclado padrão" if tem_pc else NL,
        marca if cel else "Não possui", f"{marca} 10" if cel else "Não possui", 1100 if cel else None,
        numero if linha else "Não possui", op if linha else "Não possui", dados if linha else "Não possui",
        45 if linha else None, office, OFFICE[office], usuario, logon, 250 if sap else None,
        pbi or "Não possui", PBI.get(pbi), email if sap else NL, email, usuario])
    licencas.append([cid, nome, cargo, setor, unidade, office, OFFICE[office], pbi or "Não possui", PBI.get(pbi),
                     usuario, logon, email if sap else NL, 250 if sap else None])
    if cel:
        aparelhos.append([cid, nome, setor, empresa, unidade, marca, f"{marca} 10", 1100,
                          numero if linha else "Não possui", op if linha else "Não possui",
                          dados if linha else "Não possui", 45 if linha else None])

aba("Perfil do Colaborador", [
    "ID Colaborador", "Nome", "Cargo", "Setor", "Unidade", "Empresa", "Hostname", "Equipamento", "Modelo do Computador",
    "Custo do Computador", "Monitor Principal", "Modelo Monitor Principal", "Monitor Secundário",
    "Modelo Monitor Secundário", "Custo Estimado por Monitor", "Tipo de Mouse", "Mouse", "Tipo de Teclado", "Teclado",
    "Marca do  Aparelho", "Modelo do Aparelho", "Valor Estimado do Aparelho", "Linha", "Operadora", "Dados",
    "Custo Mensal por Linha", "Licença Office", "Custo Mensal da Licença Office", "Usuário SAP", "Último Logon SAP",
    "Custo Licença SAP", "Licença Power BI", "Custo Mensal da Licença Power BI", "E-mail SAP", "E-mail Corporativo",
    "Usuário Discover"], perfil)
aba("Licenças", ["ID Colaborador", "Nome", "Cargo", "Setor", "Unidade", "Licenças Office",
                 "Custo Mensal da Licença Office", "Licenças Power BI", "Custo Mensal da Licença Power BI",
                 "Usuário SAP", "Último Logon SAP", "E-mail SAP", "Custo por Licença SAP"], licencas)
aba("Aparelhos e Linha", ["ID Colaborador", "Nome", "Setor", "Empresa", "Unidade", "Marca", "Modelo",
                          "Custo fixo por Aparelho", "Linha", "Operadora", "Dados", "Custo Mensal por Linha"], aparelhos)

itens = {"Notebook": (4200, "FIXO"), "Desktop": (2900, "FIXO"), "Monitores": (600, "FIXO"), "Mouse": (40, "FIXO"),
         "Teclado": (70, "FIXO"), "Celular": (1100, "FIXO"), "Linha": (45, "MENSAL"), "Coletor": (180, "MENSAL")}
equip = []
for item, (valor, custo) in itens.items():
    for unidade in UNIDADES:
        for setor in random.sample(list(SETORES), 3):
            q = random.randint(1, 8)
            equip.append([item, valor * q, setor, random.choice(EMPRESAS), unidade, q,
                          random.choices(["ATIVO", "ESTOQUE"], [9, 1])[0], custo])
aba("Equipamentos", ["Equipamento", "Valor Estimado", "Setor", "Empresa", "Unidade", "Quantidade", "Status", "Custo"], equip)

rede = {"Câmera": 350, "Access Point": 900, "Switch": 2500, "Rádio": 700, "NVR": 1800}
aba("Ativos de Rede", ["Unidade - Cód.", "Ativo", "Marca Ativo", "Modelo Ativo", "Valor"],
    [[u, a, f"Marca {m}", f"{a} {m}{random.randint(1, 2)}", rede[a]]
     for u in UNIDADES for a in random.choices(list(rede), [10, 5, 3, 1, 1], k=random.randint(25, 60))
     for m in random.choice("XYZ")])

alugados = []
for i in range(1, 46):
    p = random.choice(pessoas)
    tipo = random.choice(["COLETOR", "Notebook"])
    alugados.append([i, p[0], f"ALG-{i:04d}", p[3], f"Gestor {random.choice('ABCD')}", random.choice(["OK", "-"]),
                     random.choices(["EM USO", "EM ESTOQUE", "DEVOLVIDO"], [7, 2, 1])[0], p[4],
                     180 if tipo == "COLETOR" else 150, 12, tipo, (HOJE + timedelta(days=random.randint(60, 700))).isoformat(),
                     f"Fornecedor {random.choice('ABC')}"])
aba("Equipamentos Alugados", ["ID", "Nome", "Patrimonio", "Local", "Gestor", "Termo", "Status", "Empresa",
                              "Valor recorrente", "Valor Seguro", "Tipo Equipamento", "Dta Exp Contrato", "Fornecedor"], alugados)

trocas = []
for i in range(1, 51):
    p = random.choice(pessoas)
    motivo = random.choices(["Troca", "Aquisição"], [4, 1])[0]
    trocas.append([HOJE - timedelta(days=random.randint(0, 300)), p[0], p[1], p[2], p[3], f"CC-{random.randint(1, 9):03d}",
                   "Notebook modelo A", 4200, 1000 + i, "1 Ano", 5000 + i, str(3000 + i) if motivo == "Troca" else "-",
                   f"CH-{i:05d}", motivo, random.choice(["Upgrade por tempo de uso", "Equipamento avariado", "Empréstimo", "-"])])
aba("Troca de Equipamentos", ["DATA REPASSE", "USUÁRIO", "CARGO", "SETOR", "Unidade", "CENTRO", "Equipamento", "Valor",
                              "Nota", "Garantia", "PATRIMONIO ", "PATRIMONIO ANTIGO", "Chamado", "Motivo", "Observação"], trocas)
aba("Ramais Digitais", ["Nome", "Localidade", "Unidade", "Setor", "Situação"],
    [[p[0], p[3], p[3], p[2], random.choices(["INSTALADO", "NÃO USADO", "TRANSFERIDO"], [9, 2, 1])[0]] for p in random.sample(pessoas, 50)])
aba("Ramais Fisicos", ["Nome", "Localidade", "Unidade", "Setor", "Tipo de aparelho", "Valor"],
    [[p[0], p[3], p[3], p[2], *random.choice([("Aparelho Com Fio", 350), ("Aparelho Sem Fio", 480)])] for p in random.sample(pessoas, 55)])
aba("Links", ["RAZÃO SOCIAL", "DEMAIS EMPRESAS", "LOCAL", "VELOCIDADE", "VALOR UNIT", "TEXTO BREVE/ TIPO"],
    [[f"Provedor {random.choice('ABCDE')}", random.choice(EMPRESAS), random.choice(UNIDADES),
      *random.choice([("50 Mbps", 300), ("100 Mbps", 450), ("300 Mbps", 700), ("500 Mbps", 950), ("1 Gbps", 1600), ("Variável", 500)]),
      "Link de Internet"] for _ in range(32)])

SAIDA.parent.mkdir(exist_ok=True)
wb.properties.creator = "Dados fictícios"
wb.save(SAIDA)
print("Gerado:", SAIDA.name, {ws.title: ws.max_row - 1 for ws in wb})
