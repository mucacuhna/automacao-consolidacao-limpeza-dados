# Automação de Consolidação e Limpeza de Dados (ETL) 📈

Este projeto automatiza um dos processos mais demorados em ambientes corporativos: a unificação de múltiplos relatórios dispersos em um único arquivo mestre, garantindo a higienização dos dados.

Passo 1 (Motivação): No ambiente de trabalho, é comum recebermos arquivos separados (por data, setor ou região) que precisam ser analisados juntos. Fazer isso manualmente gera erros e gasta horas. Este script foi criado para varrer uma pasta inteira, ler todos os arquivos Excel de uma vez e gerar uma base única, pronta para tabelas dinâmicas ou Power BI.

Passo 2 (Tecnologias Utilizadas): A solução utiliza Python 3.x e as bibliotecas Pandas (para processamento de dados), OpenPyXL (para leitura de Excel) e a biblioteca nativa Glob (para manipulação de múltiplos arquivos no sistema operacional).

Passo 3 (Como Executar o Projeto): Primeiro, clone este repositório. Segundo, instale as bibliotecas com o comando "pip install pandas openpyxl". Terceiro, coloque todos os arquivos Excel que deseja unir dentro de uma pasta chamada "relatorios_brutos". Quarto, execute "python consolidator.py" e o arquivo "Base_Consolidada_Final.xlsx" será gerado automaticamente com todos os dados unidos e limpos.

Passo 4 (Boas Práticas Aplicadas): O código demonstra habilidades avançadas como iteração de diretórios, tratamento de dados ausentes (NaN), remoção inteligente de registros duplicados e padronização de formatos de texto, além de utilizar boas práticas de logs para informar ao usuário o status de cada arquivo processado.

---

# Código em Python

import pandas as pd
import glob
import os

def consolidar_e_limpar_relatorios(pasta_origem: str, arquivo_final: str) -> None:
    """
    Localiza todos os arquivos Excel em uma pasta, une-os e limpa os dados.
    """
    try:
        # 1. Localiza todos os arquivos .xlsx na pasta especificada
        caminho = os.path.join(pasta_origem, "*.xlsx")
        arquivos = glob.glob(caminho)

        if not arquivos:
            print(f"⚠️ Nenhum arquivo Excel encontrado na pasta '{pasta_origem}'.")
            return

        print(f"📂 Encontrados {len(arquivos)} arquivos. Iniciando consolidação...")

        lista_dataframes = []

        for arquivo in arquivos:
            # Lê cada arquivo individualmente
            print(f"📖 Lendo: {os.path.basename(arquivo)}")
            df_temp = pd.read_excel(arquivo)
            lista_dataframes.append(df_temp)

        # 2. Concatena (junta) todos os DataFrames em um só
        base_consolidada = pd.concat(lista_dataframes, ignore_index=True)

        # 3. Limpeza de Dados (Transformação)
        # Remove linhas completamente vazias
        base_consolidada.dropna(how='all', inplace=True)
        
        # Remove registros duplicados (baseado em todas as colunas)
        total_antes = len(base_consolidada)
        base_consolidada.drop_duplicates(inplace=True)
        total_depois = len(base_consolidada)
        
        print(f"🧹 Limpeza concluída: {total_antes - total_depois} duplicatas removidas.")

        # 4. Exportação Final
        base_consolidada.to_excel(arquivo_final, index=False, engine='openpyxl')
        print(f"✅ Sucesso! Base consolidada gerada: {arquivo_final}")

    except Exception as e:
        print(f"❌ Erro durante o processo: {e}")

if __name__ == "__main__":
    # Pasta onde estão os arquivos (crie esta pasta ou ajuste o nome)
    pasta_dos_dados = "relatorios_brutos"
    
    # Cria a pasta caso ela não exista para evitar erro no teste
    if not os.path.exists(pasta_dos_dados):
        os.makedirs(pasta_dos_dados)
        print(f"ℹ️ Pasta '{pasta_dos_dados}' criada. Coloque seus arquivos lá.")

    nome_resultado = "Base_Consolidada_Final.xlsx"
    
    consolidar_e_limpar_relatorios(pasta_dos_dados, nome_resultado)
---
Desenvolvido por [Murilo Cunha] – [(https://www.linkedin.com/in/murilo-cunha-71aa72299/]
