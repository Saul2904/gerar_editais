from utils import abrir_arquivo, ler_inteiro, booleano, ler_data, limpar_terminal
from gerar_arquivo import carregar_base, gerar_arquivo, gerar_excel

def menu():
    dados = dict()
    datas = dict()

    primeiro_edital = ler_inteiro("Informe o número do primeiro edital da lista: ")
    dados["edital"] = primeiro_edital
    print("\n")
    ini_inscricao = ler_data("Data de inicio das inscrições: ")
    fin_inscricao = ler_data("Data final das inscrições: ")
    datas["inscricao"] = [ini_inscricao.strftime("%d/%m/%Y"), fin_inscricao.strftime("%d/%m/%Y")]
    print("\n")
    ini_classificacao = ler_data("Data de inicio para deferimento/indeferimento e classificação/resultado: ")
    fin_classificacao = ler_data("Data de final para deferimento/indeferimento e classificação/resultado: ")
    datas["classificacao"] = [ini_classificacao.strftime("%d/%m/%Y"), fin_classificacao.strftime("%d/%m/%Y")]
    print("\n")
    ini_recursos = ler_data("Data de inicio para interposição de recurso: ")
    fin_recursos = ler_data("Data de final para interposição de recurso: ")
    datas["recursos"] = [ini_recursos.strftime("%d/%m/%Y"), fin_recursos.strftime("%d/%m/%Y")]
    print("\n")
    ini_analise = ler_data("Data de inicio para análise de recurso: ")
    fim_analise = ler_data("Data de final para análise de recurso: ")
    datas["analise"] = [ini_analise.strftime("%d/%m/%Y"), fim_analise.strftime("%d/%m/%Y")]
    print("\n")
    dados["datas"] = datas

    ams = ""
    while(not(booleano(ams))):
        ams = input("O curso pertence ao Programa de Articulação Médio-Superior - AMS (S ou N):")

    dados["ams"] = ams
    limpar_terminal()
    print("Selecione o PDF de entrada dos dados.")
    arquivo_base = abrir_arquivo()
    editais = carregar_base(arquivo_base, dados)
    gerar_arquivo("Templates\\Anexo-III.docx", editais)
    gerar_arquivo("Templates\\Anexo-VI.docx", editais)
    gerar_excel("Templates\\Anexo-IV.xlsx", editais)

menu()