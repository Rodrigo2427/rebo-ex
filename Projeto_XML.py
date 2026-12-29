import csv
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

COLUNAS = [
    "arquivo", "numero", "serie", "data_emissao", "chave_acesso",
    "emitente_cnpj", "emitente_nome", "destinatario_doc", "destinatario_nome",
    "valor_total", "icms", "ipi", "pis", "cofins",
]


def sem_namespace(elemento):
    for no in elemento.iter():
        if "}" in no.tag:
            no.tag = no.tag.split("}", 1)[1]
    return elemento


def texto(raiz, caminho):
    no = raiz.find(caminho)
    return no.text.strip() if no is not None and no.text else ""


def numero(valor):
    return float(valor) if valor else 0.0


def formato_br(valor):
    return f"{valor:,.2f}".translate(str.maketrans(",.", ".,"))


def ler_nfe(caminho):
    raiz = sem_namespace(ET.parse(caminho).getroot())
    inf = raiz.find(".//infNFe")
    if inf is None:
        raise ValueError("não é uma NF-e (infNFe não encontrado)")

    total = ".//total/ICMSTot/"
    return {
        "arquivo": caminho.name,
        "numero": texto(inf, "ide/nNF"),
        "serie": texto(inf, "ide/serie"),
        "data_emissao": (texto(inf, "ide/dhEmi") or texto(inf, "ide/dEmi"))[:10],
        "chave_acesso": inf.get("Id", "").replace("NFe", ""),
        "emitente_cnpj": texto(inf, "emit/CNPJ") or texto(inf, "emit/CPF"),
        "emitente_nome": texto(inf, "emit/xNome"),
        "destinatario_doc": texto(inf, "dest/CNPJ") or texto(inf, "dest/CPF"),
        "destinatario_nome": texto(inf, "dest/xNome"),
        "valor_total": numero(texto(inf, total + "vNF")),
        "icms": numero(texto(inf, total + "vICMS")),
        "ipi": numero(texto(inf, total + "vIPI")),
        "pis": numero(texto(inf, total + "vPIS")),
        "cofins": numero(texto(inf, total + "vCOFINS")),
    }


def salvar_csv(linhas, destino):
    with open(destino, "w", newline="", encoding="utf-8-sig") as f:
        escritor = csv.DictWriter(f, fieldnames=COLUNAS, delimiter=";")
        escritor.writeheader()
        for linha in linhas:
            # Vírgula decimal, para o Excel em português reconhecer os números
            escritor.writerow({
                c: f"{v:.2f}".replace(".", ",") if isinstance(v, float) else v
                for c, v in linha.items()
            })


def salvar_xlsx(linhas, destino):
    try:
        from openpyxl import Workbook
    except ImportError:
        print("openpyxl não instalado: gerado apenas o CSV "
              "(para o Excel: pip install openpyxl).")
        return False
    planilha = Workbook()
    aba = planilha.active
    aba.title = "Notas"
    aba.append(COLUNAS)
    for linha in linhas:
        aba.append([linha[c] for c in COLUNAS])
    planilha.save(destino)
    return True


def main():
    if len(sys.argv) < 2:
        print("Uso: python Projeto_XML.py PASTA_COM_XMLS [PASTA_DE_SAIDA]")
        sys.exit(1)

    pasta = Path(sys.argv[1])
    saida = Path(sys.argv[2]) if len(sys.argv) > 2 else pasta
    if not pasta.is_dir():
        print(f"Pasta não encontrada: {pasta}")
        sys.exit(1)
    saida.mkdir(parents=True, exist_ok=True)

    linhas, erros = [], []
    for arquivo in sorted(pasta.rglob("*.xml")):
        try:
            linhas.append(ler_nfe(arquivo))
        except (ET.ParseError, ValueError, OSError) as e:
            erros.append((arquivo.name, str(e)))

    if not linhas:
        print("Nenhuma NF-e válida encontrada.")
        for nome, motivo in erros:
            print(f"  - {nome}: {motivo}")
        sys.exit(1)

    try:
        salvar_csv(linhas, saida / "notas_consolidadas.csv")
        salvar_xlsx(linhas, saida / "notas_consolidadas.xlsx")
    except PermissionError as e:
        print(f"Sem permissão para gravar {e.filename}. "
              "Se o arquivo estiver aberto no Excel, feche e tente de novo.")
        sys.exit(1)

    total = sum(l["valor_total"] for l in linhas)
    print(f"Notas processadas: {len(linhas)}")
    print(f"Valor total: R$ {formato_br(total)}")
    print(f"Arquivos com erro: {len(erros)}")
    for nome, motivo in erros:
        print(f"  - {nome}: {motivo}")
    print(f"Arquivos gerados em: {saida}")


if __name__ == "__main__":
    main()
