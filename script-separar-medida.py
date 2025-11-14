import pandas as pd
import re
import sys
import os

def extrair_volume_unidade(descricao: str) -> (float | None, str | None):
    """
    Tenta extrair um número e uma unidade de medida de uma string de descrição.
    Retorna (None, None) se nenhum padrão for encontrado.
    """
    if not isinstance(descricao, str):
        return None, None

    # Normaliza a string para minúsculas para facilitar o match.
    descricao_lower = descricao.lower()

    # --- ATUALIZAÇÃO DA LÓGICA DE UNIDADES ---

    # 1. Definimos todas as unidades que conhecemos.
    # A ORDEM IMPORTA: Colocamos as mais longas/específicas primeiro,
    # para que "ml" tenha prioridade sobre "m", "unidades" sobre "un".
    unidades_lista = [
        'ml', 'l',
        'kg', 'g', 'mg', # Adicionado 'mg'
        'unidades', 'unid', 'unds', 'und', 'un', # Expandido 'un'
        'comprimidos', 'comp',
        'cápsulas', 'caps', 'cps', 'cp', # Expandido 'caps'
        'pastilhas', 'pst', # Adicionado 'pst'
        'gomas', # Adicionado 'gomas'
        'metro', 'm' # Adicionado 'm'
    ]

    # 2. Criamos uma string de regex (um "ou") para todas as unidades.
    # Ex: (ml|l|kg|g|unidades|unid|un|...)
    unidades_regex = '|'.join(unidades_lista)

    # 3. Criamos o padrão de busca (Regex):
    # (\d+[\.,]?\d*)   --> Grupo 1: Captura o número (com ou sem decimal)
    # \s*?              --> Separdor: 0 ou mais espaços (não-ganancioso)
    # ({unidades_regex})--> Grupo 2: Captura uma das unidades da nossa lista
    # \b                --> Word Boundary: Garante que estamos no fim da palavra
    padrao = rf'(\d+[\.,]?\d*)\s*?({unidades_regex})\b'

    # 4. Buscamos o padrão na string.
    # re.search para no *primeiro* match.
    # ex: "KIT 190ML + 150G" -> vai pegar (190, 'ml') e parar.
    match = re.search(padrao, descricao_lower)

    if match:
        try:
            # Grupo 1 é o número. Trocamos vírgula por ponto.
            volume_str = match.group(1).replace(',', '.')
            volume = float(volume_str)

            # Grupo 2 é a unidade encontrada. Colocamos em maiúsculo por padrão.
            unidade = match.group(2).upper()

            # --- Bloco de Normalização ---
            # Padroniza os sinônimos para uma única unidade
            if unidade in ['UN', 'UNID', 'UNDS', 'UND', 'UNIDADES']:
                unidade = 'UN'
            if unidade in ['COMPRIMIDOS', 'COMP']:
                unidade = 'COMP'
            if unidade in ['CÁPSULAS', 'CAPS', 'CP', 'CPS']:
                unidade = 'CAPS'
            if unidade in ['PASTILHAS', 'PST']:
                unidade = 'PST'
            if unidade in ['METRO', 'M']:
                unidade = 'M'
            # 'GOMAS', 'ML', 'L', 'G', 'KG' já estão bons

            return volume, unidade
        except Exception as e:
            # Se algo der errado (ex: float('...')), loga e retorna None
            print(f"Erro ao processar '{descricao}': {e}", file=sys.stderr)
            return None, None

    # Se nenhum padrão foi encontrado
    return None, None

# --- SCRIPT PRINCIPAL (LÓGICA DE LEITURA DE ARQUIVO) ---
def main():
    # --- CONFIGURAÇÃO ---
    # Mude aqui o nome do arquivo de entrada
    arquivo_entrada = 'RELATORIA_VENDA_OFERTA_14-11-2025.xls'
    arquivo_saida = 'produtos_processados.xlsx'
    # Mude aqui o nome exato da coluna com a descrição
    coluna_descricao = 'Embalagem'
    # --------------------

    print(f"Iniciando processamento do arquivo '{arquivo_entrada}'...")
    print(f"Lendo a coluna '{coluna_descricao}'...")

    # ATUALIZAÇÃO: Lógica de leitura robusta
    df = None # Inicializa o DataFrame como None

    try:
        # 1. Extrair a extensão do arquivo
        nome_base, extensao = os.path.splitext(arquivo_entrada)
        extensao = extensao.lower() # Normalizar para minúsculas (ex: .CSV -> .csv)

        # 2. Decidir o método de leitura baseado na extensão
        if extensao == '.csv':
            print("Arquivo .csv detectado. Usando read_csv...")
            try:
                # 'latin1' (ou 'cp1252') é comum para arquivos CSV gerados
                # em Windows em português, por causa de caracteres como 'Cód.'
                df = pd.read_csv(arquivo_entrada, encoding='latin1')
            except UnicodeDecodeError:
                print("ERRO: Falha ao ler o arquivo com encoding 'latin1'.", file=sys.stderr)
                print("Tentando com 'utf-8'...")
                df = pd.read_csv(arquivo_entrada, encoding='utf-8')

        elif extensao in ['.xls', '.xlsx']:
            print(f"Arquivo {extensao} detectado. Tentando ler como Excel...")
            try:
                # Primeira tentativa: ler como um arquivo Excel real
                df = pd.read_excel(arquivo_entrada)
            except Exception as excel_error:
                # NOVA LÓGICA: A tentativa de Excel falhou.
                # O arquivo pode ser um CSV "mentiroso" (um CSV com extensão .xls)
                print(f"...Falha ao ler como Excel. Erro: {excel_error}", file=sys.stderr)
                print("...Este pode ser um arquivo CSV salvo com a extensão errada.")
                print("...Tentando ler o mesmo arquivo como CSV (encoding 'latin1')...")
                try:
                    df = pd.read_csv(arquivo_entrada, encoding='latin1')
                except UnicodeDecodeError:
                    print("...Falha no encoding 'latin1', tentando 'utf-8'...")
                    df = pd.read_csv(arquivo_entrada, encoding='utf-8')
                except Exception as csv_error:
                    # Se ambas as tentativas falharem, desistimos.
                    print(f"ERRO: Falha ao ler o arquivo como Excel E como CSV.", file=sys.stderr)
                    print(f"O arquivo '{arquivo_entrada}' pode estar corrompido ou em formato inesperado.")
                    print(f"Erro final (CSV): {csv_error}", file=sys.stderr)
                    return

        else:
            print(f"ERRO: Formato de arquivo não suportado: '{extensao}'", file=sys.stderr)
            print("Este script só foi configurado para ler arquivos .csv, .xls, e .xlsx.")
            return

    except FileNotFoundError:
        print(f"ERRO: Arquivo '{arquivo_entrada}' não encontrado.", file=sys.stderr)
        print("Por favor, verifique se o arquivo está no mesmo diretório do script.")
        return
    except Exception as e:
        # Captura genérica para outros erros de leitura (ex: permissões)
        print(f"ERRO inesperado ao tentar ler o arquivo '{arquivo_entrada}': {e}", file=sys.stderr)
        return

    # Verificação final: Se df ainda for None, algo deu errado
    if df is None:
        print("ERRO: O DataFrame não pôde ser carregado (nenhum método de leitura funcionou).", file=sys.stderr)
        print("Verifique se o arquivo não está vazio ou corrompido.")
        return

    if coluna_descricao not in df.columns:
        print(f"ERRO: A coluna '{coluna_descricao}' não foi encontrada no arquivo!", file=sys.stderr)
        print(f"Colunas disponíveis: {df.columns.tolist()}", file=sys.stderr)
        return

    print("Extraindo volume e unidade...")
    # Aplica a função a cada linha da coluna de descrição
    # e cria duas novas colunas ('VOLUME', 'TIPO_MEDIDA') com os resultados.
    df[['VOLUME', 'TIPO_MEDIDA']] = df[coluna_descricao].apply(
        lambda desc: pd.Series(extrair_volume_unidade(desc))
    )

    print("Salvando resultados em '{arquivo_saida}'...")
    try:
        # Salva o DataFrame modificado em um NOVO arquivo Excel
        df.to_excel(arquivo_saida, index=False)
        print("\nProcessamento concluído com sucesso!")
        print(f"Abra o arquivo '{arquivo_saida}' para ver os resultados.")
    except Exception as e:
        print(f"ERRO ao salvar o arquivo de saída: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()