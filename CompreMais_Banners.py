import os
import re
import sys
from datetime import datetime

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import win32com.client


# =========================
# CAMINHOS FIXOS
# =========================
PSD_2_PRODUTOS = r"Y:\05 - Ações Comerciais\01 - Artes Promocionais\Promoções - 2025\00 - PE BOT\Grade Compre +\layout_2_produtos.psd"
PSD_1_PRODUTO  = r"Y:\05 - Ações Comerciais\01 - Artes Promocionais\Promoções - 2025\00 - PE BOT\Grade Compre +\layout_1_produto.psd"
EXCEL_PATH     = r"Y:\05 - Ações Comerciais\01 - Artes Promocionais\Promoções - 2025\00 - PE BOT\Grade Compre +\compre+.xlsm"
CADASTRO_PATH  = r"Y:\05 - Ações Comerciais\01 - Artes Promocionais\Promoções - 2025\00 - PE BOT\Cadastros_PADRAO.xlsx"
JSX_PATH       = r"Y:\05 - Ações Comerciais\01 - Artes Promocionais\Promoções - 2025\00 - PE BOT\Grade Compre +\substituir_img.jsx"

ABA_SIMULADOR = "SIMULADOR DE REBAIXA"

FILIAL_NUMERO_PARA_SIGLA = {
    1: "TO",
    3: "MAB",
    5: "PI",
    6: "MA",
    7: "PB",
    8: "CAST",
    9: "RO",
}


# =========================
# UTILITÁRIOS
# =========================
def normalizar_texto(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    return str(valor).strip()


def limpar_codigo(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    s = str(valor).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def limpar_nome_produto(nome):
    if nome is None or (isinstance(nome, float) and pd.isna(nome)):
        return ""
    nome = str(nome).strip()
    if "//" in nome:
        nome = nome.split("//")[0]
    return nome.strip()


def safe_nome_arquivo(nome):
    return re.sub(r'[\\/*?:"<>|]+', "_", str(nome))


def normalizar_colunas(df):
    novas = []
    for c in df.columns:
        s = str(c).strip().upper()
        s = s.replace(" ", "")
        for origem, dest in [
            ("Ó","O"),("Ô","O"),("Õ","O"),
            ("Á","A"),("À","A"),("Ã","A"),
            ("É","E"),("Ê","E"),
            ("Í","I"),("Ú","U"),("Ç","C"),
            (".",""),  (":",""),
        ]:
            s = s.replace(origem, dest)
        novas.append(s)
    df.columns = novas
    return df


def formatar_moeda(v):
    try:
        if pd.isna(v) or str(v).strip() == "":
            return ""
        txt = str(v).strip().replace("R$", "").strip()
        if "," in txt and "." in txt:
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", ".")
        val = float(txt)
        s = f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return f"R$ {s}"
    except Exception:
        return ""


def formatar_ate(v):
    """Formata o campo ATÉ como 'Até X und' ou 'Livre' se >= 9000."""
    try:
        if pd.isna(v) or str(v).strip() == "":
            return ""
        txt = str(v).strip().replace(",", ".")
        val = int(round(float(txt)))
        if val >= 9000:
            return "Livre"
        return f"Até {val} und"
    except Exception:
        return ""


def montar_desc_com_codigo(desc, cod):
    desc = normalizar_texto(desc)
    cod  = limpar_codigo(cod)
    if desc and cod:
        return f"{desc}\rCod. {cod}"
    if cod:
        return f"Cod. {cod}"
    return desc


def escapar_js_texto(valor):
    if valor is None:
        return ""
    texto = str(valor)
    texto = texto.replace("\\", "\\\\")
    texto = texto.replace('"', '\\"')
    texto = texto.replace("\r\n", "\\r")
    texto = texto.replace("\n",   "\\r")
    texto = texto.replace("\r",   "\\r")
    return texto


def indexar_imagens(pasta):
    indice = {}
    if not os.path.isdir(pasta):
        return indice
    extensoes = {".png", ".jpg", ".jpeg", ".webp", ".tif", ".tiff"}
    for nome in os.listdir(pasta):
        caminho = os.path.join(pasta, nome)
        if not os.path.isfile(caminho):
            continue
        base, ext = os.path.splitext(nome)
        if ext.lower() not in extensoes:
            continue
        indice[base.upper()] = os.path.abspath(caminho)
    return indice


def detectar_imagem_produto(indice, codigo, filial_sigla):
    chave_filial  = f"{codigo}_{filial_sigla}".upper()
    chave_padrao  = str(codigo).upper()
    return indice.get(chave_filial) or indice.get(chave_padrao)


def alertar_imagem_ausente(codigo, filial_sigla):
    msg = (
        f"Imagem não encontrada!\n\n"
        f"Código: {codigo}\n"
        f"Filial: {filial_sigla}\n\n"
        f"SIM = continuar sem imagem\n"
        f"NÃO = interromper tudo"
    )
    if not messagebox.askyesno("Imagem não encontrada", msg):
        raise Exception("Execução interrompida pelo usuário (imagem ausente)")


def salvar_jpg_photoshop(app, doc, caminho_saida):
    caminho_saida = os.path.abspath(caminho_saida)
    os.makedirs(os.path.dirname(caminho_saida), exist_ok=True)

    if os.path.exists(caminho_saida):
        try:
            os.remove(caminho_saida)
        except Exception:
            pass

    print(f"🖼️ Salvando JPG: {caminho_saida}")

    try:
        jpg_options = win32com.client.Dispatch("Photoshop.JPEGSaveOptions")
        jpg_options.Quality = 10
        jpg_options.EmbedColorProfile = True
        app.ActiveDocument = doc
        doc.SaveAs(caminho_saida, jpg_options, True)
    except Exception as e:
        raise RuntimeError(f"Falha no SaveAs JPG: {e}")

    if not os.path.exists(caminho_saida):
        raise RuntimeError(f"Photoshop não criou o arquivo: {caminho_saida}")

    return caminho_saida


# =========================
# LEITURA DA PLANILHA
# =========================
def carregar_simulador():
    """
    Lê a aba SIMULADOR DE REBAIXA.
    Detecta o cabeçalho automaticamente buscando a coluna FILIAL.
    Linhas completamente vazias (sem Filial e sem Cód.) separam os grupos.
    """
    # Tenta encontrar a linha de cabeçalho (procura nas primeiras 20 linhas)
    header_row = 0
    df_raw = pd.read_excel(EXCEL_PATH, sheet_name=ABA_SIMULADOR, header=None, nrows=20)
    for i, row in df_raw.iterrows():
        linha = [str(c).strip().upper() for c in row if pd.notna(c)]
        if any("FILIAL" in c for c in linha):
            header_row = i
            break

    df = pd.read_excel(EXCEL_PATH, sheet_name=ABA_SIMULADOR, header=header_row)
    df = normalizar_colunas(df)

    # Resolver aliases de colunas
    mapa = {
        "FILIAL":    ["FILIAL"],
        "COD":       ["COD", "CODIGO", "COD"],
        "DESCRICAO": ["DESCRICAO", "DESC", "DESCRICAODOPRODUTO"],
        "PRECO":     ["PRECOPR", "PRECO", "VALOR", "PRECOPROMO", "PVENDA"],
        "DE":        ["DE"],
        "ATE":       ["ATE"],
    }

    resolvidas = {}
    for chave, aliases in mapa.items():
        for alias in aliases:
            norm = alias.replace(" ", "").replace(".", "")
            if norm in df.columns:
                resolvidas[chave] = norm
                break

    faltantes = [k for k in ["FILIAL", "COD", "PRECO", "DE", "ATE"] if k not in resolvidas]
    if faltantes:
        raise ValueError(
            f"Colunas obrigatórias não encontradas: {faltantes}\n"
            f"Colunas lidas: {df.columns.tolist()}"
        )

    df["FILIAL_REF"]    = df[resolvidas["FILIAL"]]
    df["COD_REF"]       = df[resolvidas["COD"]].apply(limpar_codigo)
    df["PRECO_REF"]     = df[resolvidas["PRECO"]]
    df["DE_REF"]        = df[resolvidas["DE"]]
    df["ATE_REF"]       = df[resolvidas["ATE"]]
    df["DESCRICAO_REF"] = df[resolvidas["DESCRICAO"]].apply(normalizar_texto) if "DESCRICAO" in resolvidas else ""

    return df


def agrupar_por_linhas_vazias(df_filial):
    """
    Agrupa produtos pelas linhas em branco do Simulador.
    Uma linha é considerada 'separadora' quando não tem Filial nem Cód.
    Retorna lista de grupos, cada grupo com 1 ou 2 produtos.
    """
    grupos = []
    grupo_atual = []

    for _, row in df_filial.iterrows():
        filial = normalizar_texto(row.get("FILIAL_REF", ""))
        cod    = normalizar_texto(row.get("COD_REF", ""))

        linha_vazia = (filial == "" and cod == "")

        if linha_vazia:
            if grupo_atual:
                grupos.append(grupo_atual[:2])  # máx 2 por grupo
                grupo_atual = []
        else:
            if cod:
                grupo_atual.append(row)

    if grupo_atual:
        grupos.append(grupo_atual[:2])

    return grupos


def preparar_produto(row, cadastro_df):
    """Resolve nome/desc do cadastro e monta o dicionário do produto."""
    cod        = limpar_codigo(row.get("COD_REF", ""))
    preco      = formatar_moeda(row.get("PRECO_REF", ""))
    ate_texto  = formatar_ate(row.get("ATE_REF", ""))

    # Cruzar com cadastro
    match = cadastro_df[cadastro_df["COD"] == cod]
    if not match.empty:
        nome     = limpar_nome_produto(match.iloc[0].get("NOME", ""))
        desc_base = normalizar_texto(match.iloc[0].get("DESC", ""))
    else:
        nome     = limpar_nome_produto(row.get("DESCRICAO_REF", ""))
        desc_base = normalizar_texto(row.get("DESCRICAO_REF", ""))

    desc_final = montar_desc_com_codigo(desc_base, cod)

    return {
        "cod":   cod,
        "nome":  nome,
        "desc":  desc_final,
        "preco": preco,
        "ate":   ate_texto,
    }


# =========================
# GERAÇÃO DO JAVASCRIPT
# =========================
def gerar_js(jsx_path, filial_sigla, produtos, trocas_imagem, total_slots):
    """
    Gera o script ExtendScript para um grupo de 1 ou 2 produtos.
    Nomenclatura das camadas esperada no PSD:
      prod1_desc1, prod1_desc2, prod1_valor, prod1_ate, prod1_img
      prod2_desc1, prod2_desc2, prod2_valor, prod2_ate, prod2_img
      FILIAL (texto da UF)
    """
    jsx_norm = os.path.abspath(jsx_path).replace("\\", "/")

    js  = f'$.evalFile("{jsx_norm}");\n'
    js += "initLayerMap();\n"
    js += "suspenderHistorico('Batch Compre+', function() {\n"

    # Limpar todos os slots
    js += f"  limparSlots({total_slots});\n"

    # UF da filial
    js += f'  setTextLayerByAliases(["FILIAL","UF_FILIAL","SIGLA_FILIAL","TEXTO_FILIAL"], "{escapar_js_texto(filial_sigla)}", false);\n'

    # Preencher cada produto
    for p in produtos:
        idx = p["idx"]
        js += f'  setTextLayerByAliases(["prod{idx}_desc1"], "{escapar_js_texto(p["nome"])}", false);\n'
        js += f'  setTextLayerByAliases(["prod{idx}_desc2"], "{escapar_js_texto(p["desc"])}", false);\n'
        js += f'  setTextLayerByAliases(["prod{idx}_valor","prod{idx}_preco"], "{escapar_js_texto(p["preco"])}", true);\n'
        js += f'  setTextLayerByAliases(["prod{idx}_ate","prod{idx}_limite"], "{escapar_js_texto(p["ate"])}", true);\n'

    # Substituir imagens (Smart Objects)
    for nome_camada, caminho_img in trocas_imagem:
        caminho_img = os.path.abspath(caminho_img).replace("\\", "/")
        js += f'  substituirImagemSmartObject("{nome_camada}", "{caminho_img}");\n'

    js += "});\n"
    return js


# =========================
# UI
# =========================
class UI:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Gerador Compre+ — Simulador de Rebaixa")
        self.root.geometry("680x340")
        self.root.resizable(False, False)

        self.saida   = tk.StringVar()
        self.imagens = tk.StringVar()

        tk.Label(self.root, text="Pasta de saída (JPGs)", font=("Arial", 10)).pack(pady=(14, 0))
        tk.Entry(self.root, textvariable=self.saida, width=88).pack()
        tk.Button(self.root, text="Selecionar", command=self.sel_saida).pack(pady=(2, 10))

        tk.Label(self.root, text="Banco de imagens dos produtos", font=("Arial", 10)).pack()
        tk.Entry(self.root, textvariable=self.imagens, width=88).pack()
        tk.Button(self.root, text="Selecionar", command=self.sel_img).pack(pady=(2, 12))

        self.status_label = tk.Label(self.root, text="Aguardando início...", anchor="w", font=("Arial", 9))
        self.status_label.pack(fill="x", padx=12, pady=(4, 2))

        self.progress = ttk.Progressbar(self.root, orient="horizontal", length=640, mode="determinate")
        self.progress.pack(padx=12, pady=(0, 10), fill="x")

        tk.Button(
            self.root,
            text="▶  INICIAR",
            bg="#1a7a1a",
            fg="white",
            font=("Arial", 11, "bold"),
            command=self.root.quit
        ).pack(pady=8)

        self.root.mainloop()

    def sel_saida(self):
        p = filedialog.askdirectory()
        if p:
            self.saida.set(os.path.abspath(p))

    def sel_img(self):
        p = filedialog.askdirectory()
        if p:
            self.imagens.set(os.path.abspath(p))

    def atualizar_status(self, texto, valor=None, total=None):
        self.status_label.config(text=texto)
        if valor is not None and total and total > 0:
            self.progress["maximum"] = total
            self.progress["value"]   = valor
        self.root.update_idletasks()

    def finalizar(self):
        try:
            self.root.destroy()
        except Exception:
            pass


# =========================
# MAIN
# =========================
if __name__ == "__main__":
    ui = UI()
    PASTA_SAIDA   = ui.saida.get()
    PASTA_IMAGENS = ui.imagens.get()

    if not PASTA_SAIDA or not PASTA_IMAGENS:
        messagebox.showerror("Erro", "Selecione a pasta de saída e o banco de imagens.")
        sys.exit()

    # Validar arquivos fixos
    for caminho, nome in [
        (PSD_1_PRODUTO,  "PSD 1 produto"),
        (PSD_2_PRODUTOS, "PSD 2 produtos"),
        (EXCEL_PATH,     "Planilha Compre+"),
        (CADASTRO_PATH,  "Cadastro Padrão"),
        (JSX_PATH,       "Script JSX"),
    ]:
        if not os.path.exists(caminho):
            messagebox.showerror("Arquivo não encontrado", f"{nome}:\n{caminho}")
            sys.exit()

    # Carregar cadastro
    cadastro = pd.read_excel(CADASTRO_PATH)
    cadastro = normalizar_colunas(cadastro)
    cadastro["COD"] = cadastro["COD"].apply(limpar_codigo)
    for col in ["NOME", "DESC"]:
        if col not in cadastro.columns:
            cadastro[col] = ""

    # Carregar simulador
    ui.atualizar_status("Carregando planilha...")
    try:
        simulador = carregar_simulador()
    except Exception as e:
        messagebox.showerror("Erro ao ler planilha", str(e))
        sys.exit()

    indice_imagens = indexar_imagens(PASTA_IMAGENS)
    print(f"🗂️ Imagens indexadas: {len(indice_imagens)}")

    # Iniciar Photoshop
    try:
        app = win32com.client.Dispatch("Photoshop.Application")
        app.Visible = True
        try:
            app.DisplayDialogs = 3
        except Exception:
            pass
    except Exception as e:
        messagebox.showerror("Photoshop", f"Não foi possível iniciar o Photoshop:\n{e}")
        sys.exit()

    # Coletar todos os grupos de todas as filiais
    todos_grupos = []  # lista de (filial_sigla, grupo)

    for numero, sigla in FILIAL_NUMERO_PARA_SIGLA.items():
        df_filial = simulador[simulador["FILIAL_REF"] == numero].copy()
        df_filial = df_filial.reset_index(drop=True)

        if df_filial.empty:
            print(f"⚠️ Sem produtos para {sigla} (filial {numero})")
            continue

        grupos = agrupar_por_linhas_vazias(df_filial)
        print(f"📋 {sigla}: {len(grupos)} grupo(s)")
        for g in grupos:
            todos_grupos.append((sigla, g))

    total = len(todos_grupos)
    if total == 0:
        messagebox.showwarning("Sem dados", "Nenhum produto encontrado na planilha.")
        sys.exit()

    total_salvos = 0
    data_hoje    = datetime.now().strftime("%d%m")

    for pos, (filial_sigla, grupo) in enumerate(todos_grupos, start=1):
        n_produtos  = len(grupo)
        psd_path    = PSD_2_PRODUTOS if n_produtos == 2 else PSD_1_PRODUTO
        total_slots = 2

        # Preparar produtos
        produtos_js    = []
        trocas_imagem  = []
        cods_nome      = []

        for i, row in enumerate(grupo, start=1):
            p   = preparar_produto(row, cadastro)
            cod = p["cod"]
            cods_nome.append(cod if cod else f"s_cod_{i}")

            produtos_js.append({"idx": i, **p})

            caminho_img = detectar_imagem_produto(indice_imagens, cod, filial_sigla)
            if caminho_img:
                trocas_imagem.append((f"prod{i}_img", caminho_img))
            else:
                print(f"⚠️ Imagem ausente: {cod} ({filial_sigla})")
                try:
                    alertar_imagem_ausente(cod, filial_sigla)
                except Exception as e:
                    if "interrompida" in str(e):
                        messagebox.showwarning("Interrompido", "Processo interrompido.")
                        ui.finalizar()
                        sys.exit()

        nome_base  = safe_nome_arquivo(f"{filial_sigla}_{'_'.join(cods_nome)}_{data_hoje}")
        status_txt = f"[{pos}/{total}] {filial_sigla} — {', '.join(cods_nome)}"
        ui.atualizar_status(status_txt, pos - 1, total)
        print(f"\n📄 {status_txt}")

        doc = None
        try:
            doc = app.Open(os.path.abspath(psd_path))

            js = gerar_js(JSX_PATH, filial_sigla, produtos_js, trocas_imagem, total_slots)
            app.DoJavaScript(js)

            pasta_filial  = os.path.join(PASTA_SAIDA, filial_sigla)
            caminho_saida = os.path.join(pasta_filial, f"{nome_base}.jpg")

            salvo = salvar_jpg_photoshop(app, doc, caminho_saida)
            print(f"✅ Salvo: {salvo}")
            total_salvos += 1

            ui.atualizar_status(f"✅ {status_txt}", pos, total)

        except Exception as e:
            print(f"❌ Erro em {status_txt}: {e}")
            ui.atualizar_status(f"❌ Erro: {e}", pos, total)

        finally:
            if doc is not None:
                try:
                    doc.Close(2)
                except Exception:
                    pass

    ui.atualizar_status(f"✅ Finalizado — {total_salvos} JPGs gerados", total, total)

    try:
        messagebox.showinfo("Concluído", f"Geração finalizada!\nJPGs salvos: {total_salvos}")
    except Exception:
        pass

    ui.finalizar()
    print(f"\n✅ FINALIZADO | JPGs salvos: {total_salvos}")
