import tkinter as tk
from tkinter import filedialog
import os
from datetime import date, datetime, timedelta

def limpar_terminal() -> None:
  os.system("cls" if os.name == "nt" else "clear")

def abrir_arquivo():
    root = tk.Tk()
    root.withdraw()
    caminho_pdf = filedialog.askopenfilename(
        title="Selecione o arquivo PDF de entrada",
        filetypes=[("Arquivos PDF", "*.pdf"), ("Todos os arquivos", "*.*")],
    )
    if not caminho_pdf:
        print("Nenhum arquivo selecionado.")
        raise SystemExit
    return caminho_pdf

def ler_inteiro( mensagem: str, minimo: int | None = None, maximo: int | None = None, ) -> int:
  while True:
    entrada = input(mensagem).strip()
    try:
      valor = int(entrada)
    except ValueError:
      print("Entrada inválida. Digite um número inteiro (ex.: 1, 2, 10).")
      continue

    if minimo is not None and valor < minimo:
      print(f"Digite um número maior ou igual a {minimo}.")
      continue

    if maximo is not None and valor > maximo:
      print(f"Digite um número menor ou igual a {maximo}.")
      continue

    return valor

def booleano(entrada: str, minimo: int | None = None, maximo: int | None = None,) -> any:
       if entrada .upper() in("S","SIM"):
          return "Sim"
       elif entrada.upper() in("N","NÃO","NAO"):
          return "Não"
       else:
          return False

def calcular_pascoa(ano: int) -> date:
  """Calcula a data da Páscoa (algoritmo anônimo gregoriano)."""
  a = ano % 19
  b = ano // 100
  c = ano % 100
  d = b // 4
  e = b % 4
  f = (b + 8) // 25
  g = (b - f + 1) // 3
  h = (19 * a + b - d - g + 15) % 30
  i = c // 4
  k = c % 4
  l_val = (32 + 2 * e + 2 * i - h - k) % 7
  m = (a + 11 * h + 22 * l_val) // 451
  mes = (h + l_val - 7 * m + 114) // 31
  dia = ((h + l_val - 7 * m + 114) % 31) + 1
  return date(ano, mes, dia)

def feriados_nacionais_e_sp(
    ano: int,
    incluir_facultativos_comuns: bool = False,
) -> set[date]:
  """Retorna feriados nacionais e estadual de SP para o ano informado."""
  pascoa = calcular_pascoa(ano)
  sexta_santa = pascoa - timedelta(days=2)

  feriados = {
      date(ano, 1, 1),  # Confraternização Universal
      sexta_santa,  # Paixão de Cristo (feriado móvel)
      date(ano, 4, 21),  # Tiradentes
      date(ano, 5, 1),  # Dia do Trabalho
      date(ano, 7, 9),  # Revolução Constitucionalista / Data Magna (SP)
      date(ano, 9, 7),  # Independência do Brasil
      date(ano, 10, 12),  # Nossa Senhora Aparecida
      date(ano, 11, 2),  # Finados
      date(ano, 11, 15),  # Proclamação da República
      date(ano, 11, 20),  # Dia Nacional de Zumbi e da Consciência Negra
      date(ano, 11, 28),
      date(ano, 12, 2),
      date(ano, 12, 25),  # Natal
  }

  if incluir_facultativos_comuns:
    feriados.update({
        pascoa - timedelta(days=48),  # Carnaval (segunda)
        pascoa - timedelta(days=47),  # Carnaval (terça)
        pascoa + timedelta(days=60),  # Corpus Christi
    })

  return feriados


def ler_data(mensagem: str) -> date:
  while True:
    texto = input(mensagem).strip()
    try:
      return datetime.strptime(texto, "%d/%m/%Y").date()
    except ValueError:
      print("Data inválida. Use o formato DD/MM/AAAA (ex.: 15/12/2026).")

def somar_dias_uteis(
    data_inicial: date,
    dias_uteis: int,
    incluir_facultativos_comuns: bool = False,
) -> date:
  atual = data_inicial
  restantes = dias_uteis
  passo = 1 if dias_uteis >= 0 else -1

  # Guarda feriados por ano para suportar contagem que cruza a virada do ano
  cache_feriados: dict[int, set[date]] = {}

  while restantes != 0:
    atual += timedelta(days=passo)
    if atual.year not in cache_feriados:
      cache_feriados[atual.year] = feriados_nacionais_e_sp(
          atual.year,
          incluir_facultativos_comuns=incluir_facultativos_comuns,
      )

    feriados_ano = cache_feriados[atual.year]
    if atual.weekday() < 5 and atual not in feriados_ano:
      restantes -= passo

  return atual.strftime("%d/%m/%Y")

def mapear_dias(dia):
   mapa_dias = {
    "Segunda": "segunda-feira",
    "Terça": "terça-feira",
    "Quarta": "quarta-feira",
    "Quinta": "quinta-feira",
    "Sexta": "sexta-feira",
    "Sábado": "sábado",
    "Domingo": "domingo",
  }
   return mapa_dias.get(dia, dia)

def data_por_extenso():
  meses = {
    1: "janeiro",
    2: "fevereiro",
    3: "março",
    4: "abril",
    5: "maio",
    6: "junho",
    7: "julho",
    8: "agosto",
    9: "setembro",
    10: "outubro",
    11: "novembro",
    12: "dezembro",
  }
  hoje = date.today()
  return f"{hoje.day} de {meses[hoje.month]} de {hoje.year}"
