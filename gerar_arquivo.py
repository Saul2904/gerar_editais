from datetime import datetime
from operator import itemgetter
from pathlib import Path
import re
from docxtpl import DocxTemplate
import pdfplumber
from utils import data_por_extenso, ler_inteiro, limpar_terminal, mapear_dias
from openpyxl import load_workbook

def ler_celula(table, row_idx, col_idx):
  if row_idx < len(table) and col_idx < len(table[row_idx]):
    return (table[row_idx][col_idx] or "").strip()
  return ""

def nome_ate_quebra(texto):
  primeira_linha = texto.splitlines()[0].strip() if texto.splitlines() else ""
  return re.sub(r'[\\/:*?"<>|]+', "-", primeira_linha).strip(" .")

def extrair_curso(primeira_pagina) -> str:
  texto = primeira_pagina.extract_text() or ""
  linhas = texto.splitlines()
  curso = linhas[1].strip() if len(linhas) > 1 else ""
  return curso.replace("CST em ", "")

def extrair_ano_semestre(primeira_pagina) -> str:
  texto = primeira_pagina.extract_text() or ""
  linhas = texto.splitlines()
  curso = linhas[0].strip() if len(linhas) > 1 else ""
  return curso.replace("ABERTURA DE EDITAIS INTERNOS", "")

def tabela_valida(table) -> bool:
  if not table:
    return False

  try:
    cabecalho = (ler_celula(table, 0, 1) or "").strip().lower()
  except IndexError:
    return False

  return bool(cabecalho) and cabecalho != "disciplina e c/h"

def _eh_nova_planilha(table: list[list[str | None]]) -> bool:
  cabecalho = ler_celula(table, 0, 1).lower()
  if cabecalho == "disciplina e c/h":
    return True

  marcadores = ("período", "periodo", "semestre")
  celula_0_0 = ler_celula(table, 0, 0).lower()
  celula_1_0 = ler_celula(table, 1, 0).lower()
  if any(m in celula_0_0 or m in celula_1_0 for m in marcadores):
    return True

  texto_disciplina = ler_celula(table, 0, 1) or ler_celula(table, 1, 1)
  if re.search(r"\b\d+\s*h\b", texto_disciplina, flags=re.IGNORECASE):
    return True

  return False

def _detectar_destino_continuacao(texto: str) -> str:
  texto_min = texto.strip().lower()
  if texto_min.startswith("objetivo"):
    return "objetivo"
  return "ementa"

def _extrair_texto_fragmento(table: list[list[str | None]]) -> str:
  partes: list[str] = []
  for row in table:
    for celula in row or []:
      texto = (celula or "").strip()
      if texto:
        partes.append(texto)
  return " ".join(partes).strip()

def coletar_tabelas_pdf(pdf) -> list[dict]:
  itens: list[dict] = []

  for page in pdf.pages:
    for table in page.extract_tables():
      if not table:
        continue

      if itens and not _eh_nova_planilha(table):
        texto_extra = _extrair_texto_fragmento(table)
        if texto_extra:
          destino = _detectar_destino_continuacao(texto_extra)
          itens[-1]["extras"][destino].append(texto_extra)
        continue

      itens.append({
          "table": table,
          "extras": {"objetivo": [], "ementa": []},
      })

  return itens

def _concatenar_texto(base: str, partes_extras: list[str]) -> str:
  base_limpa = (base or "").replace("\n", " ").strip()
  complemento = " ".join(
      parte.replace("\n", " ").strip() for parte in partes_extras if parte.strip()
  )
  if base_limpa and complemento:
    return f"{base_limpa} {complemento}".strip()
  return complemento or base_limpa

def extrair_campos_brutos(table) -> dict[str, str]:
  return {
      "periodo_turno": ler_celula(table, 0, 0) or ler_celula(table, 1, 0),
      "disciplina": ler_celula(table, 0, 1) or ler_celula(table, 1, 1),
      "area": ler_celula(table, 0, 2) or ler_celula(table, 1, 2),
      "tipo": ler_celula(table, 0, 3) or ler_celula(table, 1, 3),
      "horario": ler_celula(table, 0, 4) or ler_celula(table, 1, 4),
      "observacoes": ler_celula(table, 0, 5) or ler_celula(table, 1, 5),
      "objetivo": ler_celula(table, 1, 1) or ler_celula(table, 2, 1),
      "ementa": ler_celula(table, 2, 1) or ler_celula(table, 3, 1),
  }

def parsear_disciplina(texto_disciplina: str) -> tuple[str, str]:
  linhas_limpas = [
      linha.strip() for linha in texto_disciplina.splitlines() if linha.strip()
  ]
  if not linhas_limpas:
    return "", ""

  ultima_linha = linhas_limpas[-1]
  if re.fullmatch(r"\d+\s*h", ultima_linha, flags=re.IGNORECASE):
    numero_horas = re.sub(r"\s*h$", "", ultima_linha, flags=re.IGNORECASE)
    carga = f"{numero_horas} horas"
    nome_disciplina = " ".join(linhas_limpas[:-1])
  else:
    carga = ""
    nome_disciplina = " ".join(linhas_limpas)

  return nome_disciplina, carga

def parsear_periodo_turno(texto_periodo: str) -> tuple[str, str]:
  linhas = [
      linha.strip() for linha in texto_periodo.splitlines() if linha.strip()
  ]
  periodo = linhas[0] if len(linhas) > 0 else ""
  turno = linhas[1] if len(linhas) > 1 else ""
  return periodo, turno

def parsear_dias_e_horario(texto_horario: str) -> tuple[str, str]:
  linhas_horario = [
      linha.strip() for linha in texto_horario.splitlines() if linha.strip()
  ]
  dias_brutos = [
      linha.split(":", maxsplit=1)[0].strip() for linha in linhas_horario
  ]
  dias_formatados = " e ".join(
      mapear_dias(dia.strip().capitalize()) for dia in dias_brutos
  )
  horario_formatado = " e ".join(linhas_horario)
  return dias_formatados, horario_formatado

def gerar_texto_semestre(valor):
  match = re.search(r"\b(\d{4})/([12])\b", valor)
  if match:
    ano, semestre = match.groups()
    return f"{semestre}° semestre de {ano}"

def parsear_vigencia_e_tipo(
    observacoes: str, tipo: str
) -> tuple[str, str, str]:
  semestre_texto = gerar_texto_semestre(observacoes)

  eh_indeterminado = tipo.strip().lower() == "indeterminado"
  indeterminado = "X" if eh_indeterminado else ""
  determinado = "" if eh_indeterminado else "X"
  return semestre_texto, indeterminado, determinado

def aplicar_flags_ams(ams: str) -> dict[str, str]:
  ams_sim = ""
  ams_nao = ""
  if ams == "Sim":
    ams_sim = "X"
  else:
    ams_nao = "X"
  return {"sim": ams_sim, "nao": ams_nao}

def solicitar_natureza(disciplina: str) -> dict[str, str]:
  natureza = ler_inteiro(
      f"Qual a natureza da disciplina {disciplina}?\n"
      "1 - Básica\n"
      "2 - Profissionalizante\n"
      "3 - Línguas estrangeiras\n",
      1,
      3,
  )
  limpar_terminal()

  return {
      "basica": "X" if natureza == 1 else "",
      "profissionalizante": "X" if natureza == 2 else "",
      "estrangeiras": "X" if natureza == 3 else "",
  }

def solicitar_motivo_abertura(
    disciplina: str, motivo_atual: str
) -> dict[str, str]:
  campos_motivo = {
      "afastamento": "",
      "cargo_confianca": "",
      "cargo_politico": "",
      "adm_centaral": "",
      "org_publicos": "",
      "div_extraordinaria": "",
      "jorn_integral": "",
      "cgesg": "",
      "licenca": "",
      "outros": "",
      "motivo": motivo_atual,
  }

  mapa_chaves = {
      1: "afastamento",
      2: "cargo_confianca",
      3: "cargo_politico",
      4: "adm_centaral",
      5: "org_publicos",
      6: "div_extraordinaria",
      7: "jorn_integral",
      8: "cgesg",
      9: "licenca",
      10: "outros",
  }

  virtude = ler_inteiro(
      f"Qual o motivo da abertura do edital para a disciplina {disciplina}?\n"
      "1 - Autorização do afastamento nos termos da Deliberação Ceeteps n."
      " 4/1997 ou Deliberação Ceeteps n. 5/1997\n"
      "2 - Designação para assumir função ou cargo em confiança\n"
      "3 - Decisão partidária para concorrência a cargo eletivo (cargos"
      " políticos)\n"
      "4 - Autorização para realização de projetos de interesse da"
      " Administração Central\n"
      "5 - Autorização para realização de projetos de interesse de outros órgãos"
      " públicos\n"
      "6 - Autorização para divisão de turma ou abertura de turma"
      " extraordinária\n"
      "7 - Autorização para desenvolvimento de Projeto em Regime de Jornada"
      " Integral\n"
      "8 - Autorização nos termos do Artigo 6º, §2º da Instrução CGESG n."
      " 03/2026\n"
      "9 - Licença\n"
      "10 - Outros\n",
      1,
      10,
  )
  limpar_terminal()

  chave_marcada = mapa_chaves.get(virtude)
  if chave_marcada:
    campos_motivo[chave_marcada] = "X"

  if virtude < 10:
    campos_motivo["motivo"] = ""

  return campos_motivo

def montar_dicionario(
    campos: dict[str, str],
    curso: str,
    ano_semestre: str,
    dados_externos: dict[any, any],
    dados_extras: dict[str, any] | None = None,
) -> dict | None:
  periodo, turno = parsear_periodo_turno(campos["periodo_turno"])
  nome_disciplina, carga = parsear_disciplina(campos["disciplina"])
  dias, horario = parsear_dias_e_horario(campos["horario"])
  semestre_texto, indeterminado, determinado = parsear_vigencia_e_tipo(
      campos["observacoes"], campos["tipo"]
  )

  edital, datas, ams = itemgetter("edital", "datas", "ams")(dados_externos)
  status_ams = aplicar_flags_ams(ams)

  dados = {
      "periodo": periodo,
      "turno": turno,
      "disciplina": nome_disciplina,
      "area": campos["area"].replace("•", "").strip().replace("\n", ", "),
      "carga": carga,
      "dias": dias,
      "horario": horario,
      "semestre": semestre_texto or ano_semestre,
      "objetivo": campos["objetivo"].replace("\n", "").strip(),
      "ementa": campos["ementa"].replace("\n", "").strip(),
      "indeterminado": indeterminado,
      "determinado": determinado,
      "curso": curso,
      "numero": edital,
      "motivo": campos["observacoes"].replace("\n", " "),
      "ams_sim": status_ams["sim"],
      "ams_nao": status_ams["nao"],
      "inicio_inscricao": datas["inscricao"][0],
      "fim_inscricao": datas["inscricao"][1],
      "inicio_classificacao": datas["classificacao"][0],
      "fim_classificacao": datas["classificacao"][1],
      "inicio_recursos": datas["recursos"][0],
      "fim_recursos": datas["recursos"][1],
      "inicio_analise": datas["analise"][0],
      "fim_analise": datas["analise"][1],
      "determinacao": "DETERMINADO" if determinado == "X" else "INDETERMINADO",
      "hoje": data_por_extenso(),
      **(dados_extras or {}),
  }

  nome_pasta = nome_ate_quebra(
      f"EDITAL N° {edital}_{dados['disciplina'].replace(' ', '_')}_{dados['turno']}"
  )
  if not nome_pasta:
    return None

  dados["pasta"] = nome_pasta
  return dados

def solicitar_carga_presencial(disciplina: str) -> int:
  carga_presencial = ler_inteiro(
      f"Qual a carga presencial da disciplina {disciplina} em porcentagem"
      " (somente números): "
  )
  limpar_terminal()
  return carga_presencial

def gerar_arquivo(nome_template: str | Path, editais: list[dict]) -> None:
  if not editais:
    print("Nenhum edital encontrado para gerar arquivos.")
    return

  for edital in editais:
    template = DocxTemplate(nome_template)
    template.render(edital)

    pasta_saida = Path("Saida") / edital["pasta"]
    pasta_saida.mkdir(parents=True, exist_ok=True)

    caminho = Path(nome_template)
    template.save(pasta_saida / f"{caminho.name}")

def carregar_base(
    caminho_base, dados_externos: dict[str, any]
) -> list[dict]:
  editais: list[dict] = []
  ano_atual = datetime.now().year

  with pdfplumber.open(caminho_base) as pdf:
    if not pdf.pages:
      return editais

    curso = extrair_curso(pdf.pages[0])
    ano_semestre = extrair_ano_semestre(pdf.pages[0])
    itens = coletar_tabelas_pdf(pdf)

    for item in itens:
      table = item["table"]
      if not tabela_valida(table):
        continue

      campos = extrair_campos_brutos(table)
      if not campos["periodo_turno"] and not campos["disciplina"]:
        continue

      campos["objetivo"] = _concatenar_texto(
          campos["objetivo"], item["extras"]["objetivo"]
      )
      campos["ementa"] = _concatenar_texto(
          campos["ementa"], item["extras"]["ementa"]
      )

      nome_disciplina, _ = parsear_disciplina(campos["disciplina"])
      natureza_flags = solicitar_natureza(nome_disciplina)
      motivo_flags = solicitar_motivo_abertura(
          nome_disciplina, campos["observacoes"].replace("\n", " ")
      )
      carga_presencial = solicitar_carga_presencial(nome_disciplina)

      dados_extras = {
          "ano": ano_atual,
          "carga_presencial": carga_presencial,
          **natureza_flags,
          **motivo_flags,
      }

      edital = montar_dicionario(
          campos, curso, ano_semestre, dados_externos, dados_extras
      )
      if not edital:
        continue

      editais.append(edital)
      dados_externos["edital"] += 1

  return editais

def gerar_excel(nome_template: str | Path, editais: list[dict]):
  if not editais:
    print("Nenhum edital encontrado para gerar arquivos.")
    return

  for edital in editais:
    template = load_workbook(nome_template)
    aba = template["PONTUAÇÃO DOCENTE"]
    aba.protection.disable()

    aba["G10"] = f"{edital["numero"]}/{edital ["ano"]}"
    aba["C11"] = edital["disciplina"]
    aba["C12"] = edital["area"]

    pasta_saida = Path("Saida") / edital["pasta"]
    pasta_saida.mkdir(parents=True, exist_ok=True)

    caminho = Path(nome_template)
    template.save(pasta_saida / f"{caminho.name}")
