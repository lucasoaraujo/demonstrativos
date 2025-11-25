from modulos.balanco import gerar_balanco

caminho_excel = "dados/Balancete.xlsx"
caminho_saida = "relatorios"
caminho_logo = "logomarca.png"  # Caminho do seu logo

gerar_balanco(caminho_excel, caminho_saida, caminho_logo=caminho_logo)
