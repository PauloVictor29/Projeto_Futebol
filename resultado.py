import pandas as pd
import requests
from io import StringIO

# URL da Wikipedia (Temporada 2024 - a mais completa)
URL_WIKI = "https://pt.wikipedia.org/wiki/Temporada_do_Sport_Club_Corinthians_Paulista_de_2024"

def coletar_dados_corinthians():
    print("🦅 Acessando dados estáveis do Corinthians...")
    
    headers = {'User-Agent': 'Mozilla/5.0'}
    
    try:
        response = requests.get(URL_WIKI, headers=headers)
        tabelas = pd.read_html(StringIO(response.text))
        
        artilharia = pd.DataFrame()
        resultados = pd.DataFrame()

        # Procurando as tabelas corretas no meio das 28 encontradas
        for i, tb in enumerate(tabelas):
            # Identifica Artilharia
            if 'Jogador' in tb.columns and 'Gols' in str(tb.columns):
                artilharia = tb
            # Identifica Resultados (procura por Mandante/Visitante ou Placar)
            if 'Mandante' in tb.columns or 'Placar' in tb.columns:
                if len(tb) > 5: # Garante que não é uma tabela pequena de legenda
                    resultados = tb

        # Verificação de segurança para evitar o erro "At least one sheet must be visible"
        if artilharia.empty and resultados.empty:
            print("❌ Não foi possível mapear as tabelas automaticamente.")
            return

        with pd.ExcelWriter("Projeto_Corinthians_Final.xlsx", engine='openpyxl') as writer:
            if not artilharia.empty:
                artilharia.to_excel(writer, sheet_name='Artilharia', index=False)
                print("✅ Aba de Artilharia criada.")
            if not resultados.empty:
                resultados.to_excel(writer, sheet_name='Resultados', index=False)
                print("✅ Aba de Resultados criada.")

        print("\n🚀 SUCESSO! Arquivo 'Projeto_Corinthians_Final.xlsx' pronto para o Power BI.")

    except Exception as e:
        print(f"❌ Erro crítico: {e}")

if __name__ == "__main__":
    coletar_dados_corinthians()