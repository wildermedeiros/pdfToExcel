import pdfplumber
import pandas as pd
import openpyxl

# Configurações
arquivo_pdf = 'data.pdf'
arquivo_saida = 'dados_tratados.xlsx'

dados_totais = []

print(f"Iniciando leitura de {arquivo_pdf}...")

with pdfplumber.open(arquivo_pdf) as pdf:
    # Itera sobre todas as páginas
    for i, page in enumerate(pdf.pages):
        # Extrai a tabela da página atual
        # O método extract_table retorna uma lista de listas: [['Nome', 'Valor'], ['João', '100']]
        tabela = page.extract_table()

        if tabela:
            # Se for a primeira página, pegamos tudo (incluindo cabeçalho)
            if i == 0:
                dados_totais.extend(tabela)
            else:
                # TRATAMENTO DE CABEÇALHO REPETIDO:
                # Em relatórios gerados por sistema, o cabeçalho costuma repetir em cada página.
                # Se a estrutura for idêntica, removemos a primeira linha das páginas seguintes.

                # Verifica se a primeira linha da página atual é igual ao cabeçalho já capturado
                if tabela[0] == dados_totais[0]:
                    dados_totais.extend(tabela[1:])  # Pula o cabeçalho
                else:
                    dados_totais.extend(tabela)  # Adiciona tudo (caso não tenha cabeçalho repetido)

        # Feedback visual a cada 10 páginas para você saber que não travou
        if (i + 1) % 10 == 0:
            print(f"Processadas {i + 1} páginas...")

print(f"Leitura finalizada. Total de linhas extraídas: {len(dados_totais)}")

# Criação do DataFrame
# Assume que a primeira linha capturada é o cabeçalho definitivo
if dados_totais:
    df = pd.DataFrame(dados_totais[1:], columns=dados_totais[0])

    def limpar_valor_ptbr(valor):
        if pd.isna(valor) or valor == '':
            return valor

        # 1. Garante que é string e remove espaços das pontas (incluindo \n e \t)
        valor_limpo = str(valor).strip()

        # 2. Remove caracteres indesejados comuns em PDF (R$, espaços internos, etc)
        # Removemos o ponto de milhar AQUI. Se remover depois, confunde com decimal.
        valor_limpo = valor_limpo.replace('R$', '').replace(' ', '').replace('.', '')

        # 3. Tratamento para números negativos entre parênteses: (1500,00) virar -1500,00
        if '(' in valor_limpo or ')' in valor_limpo:
            valor_limpo = valor_limpo.replace('(', '-').replace(')', '')

        # 4. Substitui a vírgula decimal por ponto (padrão Python/US)
        valor_limpo = valor_limpo.replace(',', '.')

        return valor_limpo


    # --- APLICAÇÃO NO DATAFRAME ---

    coluna_alvo = df.columns[-1]

    # Primeiro limpamos a string
    df[coluna_alvo] = df[coluna_alvo].apply(limpar_valor_ptbr)

    # Agora convertemos. Se ainda der erro, o 'coerce' vai zerar,
    # mas agora a chance é mínima.
    df[coluna_alvo] = pd.to_numeric(df[coluna_alvo], errors='coerce')

    # Check final
    print(df[coluna_alvo].head())

    # Salva para Excel
    df.to_excel(arquivo_saida, index=False)
    print(f"Sucesso! Arquivo salvo como: {arquivo_saida}")
else:
    print("Nenhuma tabela foi encontrada no PDF.")