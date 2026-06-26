import streamlit as st
import re
from PIL import Image
import pytesseract
from docx import Document
from docx.shared import Pt
from PyPDF2 import PdfReader

# =========================
# ⚠️ CONFIGURAÇÃO OCR (Windows)
# =========================
pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

# =========================
# 📄 OCR (imagem → texto)
# =========================
def ler_imagem(file):
    imagem = Image.open(file)
    texto = pytesseract.image_to_string(imagem)
    return texto

# =========================
# 📄 PDF → texto
# =========================
def ler_pdf(file):
    reader = PdfReader(file)
    texto = ""
    for page in reader.pages:
        texto += page.extract_text()
    return texto

# =========================
# 🧠 LIMPAR TEXTO
# =========================
def limpar_texto(texto):
    texto = texto.replace("\n", " ")
    texto = re.sub(r"\s+", " ", texto)
    return texto.strip()

# =========================
# 🔎 EXTRAÇÕES BASE
# =========================
def extrair(padrao, texto):
    match = re.search(padrao, texto, re.IGNORECASE)
    return match.group(1).strip() if match else ""

def extrair_simples(padrao, texto):
    match = re.search(padrao, texto)
    return match.group(0).strip() if match else ""

def extrair_email(texto):
    res = re.findall(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", texto)
    return res[0] if res else ""

def extrair_telefone(texto):
    res = re.findall(r"\(?\d{2}\)?\s?\d{4,5}-?\d{4}", texto)
    return res[0].strip() if res else ""

# =========================
# ✅ EXTRAÇÃO PROFISSIONAL
# =========================
def extrair_dados(texto):

    texto = limpar_texto(texto)
    dados = {}

    # ✅ Razão Social
    dados["razao_social"] = extrair(
        r"NOME EMPRESARIAL\s*(.*?)\s*T[IÍ]TULO",
        texto
    )

    # ✅ Nome Fantasia
    dados["fantasia"] = extrair(
        r"T[IÍ]TULO DO ESTABELECIMENTO.*?\s(.*?)\s*PORTE",
        texto
    )

    # ✅ CNPJ
    dados["cnpj"] = extrair_simples(
        r"\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}",
        texto
    )

    # ✅ ENDEREÇO (CORRIGIDO)
    endereco = extrair(
        r"LOGRADOURO\s*([A-Z0-9\s\-\.]+?)\s*(?:NUMERO|NÚMERO)",
        texto
    )

    numero = extrair(
        r"(?:NUMERO|NÚMERO)\s*(\d+)",
        texto
    )

    complemento = extrair(
        r"COMPLEMENTO\s*(.*?)\s*(?:CEP|BAIRRO)",
        texto
    )

    dados["endereco"] = f"{endereco}, {numero}".strip()

    if complemento:
        dados["endereco"] += f" - {complemento}"

    # ✅ BAIRRO (CORRIGIDO DEFINITIVO)
    bairro = extrair(r"BAIRRO.*?\s([A-Z\s]+?)\s*MUNIC", texto)
    bairro = bairro.strip()
    bairro = re.sub(r"^[O0]\s+", "", bairro)

    dados["bairro"] = bairro

    # ✅ Cidade
    dados["cidade"] = extrair(
        r"MUNIC[IÍ]PIO\s*(.*?)\s*UF",
        texto
    )

    # ✅ UF
    dados["uf"] = extrair(
        r"UF\s*([A-Z]{2})",
        texto
    )

    # ✅ CEP
    cep = extrair_simples(r"\d{2}\.?\d{3}-?\d{3}", texto)
    if cep:
        cep = cep.replace(".", "")
        if len(cep) == 8:
            cep = f"{cep[:5]}-{cep[5:]}"
    dados["cep"] = cep

    # ✅ Telefone
    dados["telefone"] = extrair_telefone(texto)

    # ✅ Email
    email = extrair_email(texto)

    if "TELEFONE" in email.upper():
        email = email.split("TELEFONE")[0]

    if "AEROTELEFONE" in email:
        email = email.replace("AEROTELEFONE", "AERO")

    dados["email"] = email.lower()

    return dados

# =========================
# 📄 GERAR WORD
# =========================
def gerar_word(dados):

    doc = Document()
    table = doc.add_table(rows=23, cols=2)
    table.style = 'Table Grid'

    def set_font(cell):
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.name = 'Times New Roman'
                r.font.size = Pt(10)

    campos = [
        ("Tipo de cadastro:", "( X ) Novo fornecedor ( ) Expandir fornecedor ( ) Atualizar dados"),

        ("Razão Social:", dados.get("razao_social","")),
        ("Nome fantasia:", dados.get("fantasia","")),
        ("CNPJ / CPF:", dados.get("cnpj","")),

        ("Inscrição Estadual:", ""),
        ("Inscrição Municipal:", ""),

        ("Endereço Completo:", dados.get("endereco","")),
        ("Bairro:", dados.get("bairro","")),
        ("Cidade:", dados.get("cidade","")),
        ("UF:", dados.get("uf","")),
        ("CEP:", dados.get("cep","")),

        ("Telefone contato:", dados.get("telefone","")),
        ("Nome do Responsável:", ""),
        ("E-mail:", dados.get("email","")),

        ("Empresa:", "( X )1000 - BSB ( )2000 - QTE ( )1400 - Participações"
        "\n"),

        ("Grupo de Contas:", "( X )FLOC - Fornecedor local ( )FEST - Fornecedor estrangeiro"
        "\n"),

        ("Impostos:", "(    )PIS___%                     (    )COFINS___%\n "
         "\n"
                      "(    )CSLL - Aliquota:____%       (    )INSS - Aliquota:____%\n"
         "\n"
                      "(    )IRRF - Aliquota:____%       (    )ISS - Aliquota:____%"),

        ("Forma de Pagamento:", "(   )Boleto    (   )TED"),

        (                              "Dados Bancários",
        "(No caso de depósito é Obrigatório Envio de Comprovante de Conta Bancária)"),

        ("Banco:", ""),
        ("Agência:", ""),
        ("Conta:", ""),

        ("Observação:", "Gerado automaticamente")
    ]

    for i, (campo, valor) in enumerate(campos):
        table.cell(i, 0).text = campo
        table.cell(i, 1).text = valor
        set_font(table.cell(i, 0))
        set_font(table.cell(i, 1))

    # Ajuste visual (largura)
    for row in table.rows:
        row.cells[0].width = Pt(180)
        row.cells[1].width = Pt(320)

    caminho = "resultado.docx"
    doc.save(caminho)

    return caminho

# =========================
# 🖥️ INTERFACE
# =========================
st.title("📄 Cadastro Automático de Fornecedor")

arquivo = st.file_uploader("Envie PDF ou Imagem", type=["pdf","png","jpg","jpeg"])

if arquivo:

    if arquivo.type == "application/pdf":
        texto = ler_pdf(arquivo)
    else:
        texto = ler_imagem(arquivo)

    st.subheader("📜 Texto extraído:")
    st.write(texto[:1500])

    st.subheader("🔍 TEXTO COMPLETO EXTRAÍDO")
    st.text(texto)

    dados = extrair_dados(texto)

    st.subheader("📊 Dados encontrados:")
    st.json(dados)

    caminho = gerar_word(dados)

    with open(caminho, "rb") as f:
        st.download_button(
            "📥 Baixar formulário Word",
            f,
            "formulario.docx"
        )