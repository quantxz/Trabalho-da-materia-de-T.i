from openpyxl import Workbook

alunos_30 = [
    ["Ana Souza", "Engenharia de Software"],
    ["Bruno Lima", "Ciência da Computação"],
    ["Carlos Mendes", "Sistemas de Informação"],
    ["Daniela Rocha", "Análise e Desenvolvimento de Sistemas"],
    ["Eduardo Alves", "Engenharia da Computação"],
    ["Fernanda Costa", "Ciência da Computação"],
    ["Gabriel Martins", "Sistemas de Informação"],
    ["Helena Ribeiro", "Engenharia de Software"],
    ["Igor Carvalho", "Análise e Desenvolvimento de Sistemas"],
    ["Juliana Gomes", "Ciência da Computação"],
    ["Lucas Fernandes", "Engenharia da Computação"],
    ["Mariana Barbosa", "Sistemas de Informação"],
    ["Nicolas Duarte", "Engenharia de Software"],
    ["Olivia Teixeira", "Análise e Desenvolvimento de Sistemas"],
    ["Paulo Henrique", "Ciência da Computação"],
    ["Queila Nunes", "Sistemas de Informação"],
    ["Rafael Freitas", "Engenharia da Computação"],
    ["Sabrina Lopes", "Engenharia de Software"],
    ["Thiago Pinto", "Análise e Desenvolvimento de Sistemas"],
    ["Ursula Batista", "Ciência da Computação"],
    ["Victor Araujo", "Sistemas de Informação"],
    ["Wesley Cardoso", "Engenharia de Software"],
    ["Xavier Moura", "Engenharia da Computação"],
    ["Yasmin Farias", "Ciência da Computação"],
    ["Zeca Moreira", "Análise e Desenvolvimento de Sistemas"],
    ["André Castro", "Sistemas de Informação"],
    ["Bianca Sales", "Engenharia de Software"],
    ["Caio Peixoto", "Ciência da Computação"],
    ["Diego Pacheco", "Engenharia da Computação"],
    ["Elisa Fonseca", "Análise e Desenvolvimento de Sistemas"],
]

alunos_25 = alunos_30[:25] 


def criar_excel(nome_arquivo, dados):
    wb = Workbook()
    ws = wb.active
    ws.title = "Alunos"

    for linha in dados:
        ws.append(linha)

    wb.save(nome_arquivo)


criar_excel("alunos_30.xlsx", alunos_30)
criar_excel("alunos_25.xlsx", alunos_25)

print("Arquivos criados com sucesso!")