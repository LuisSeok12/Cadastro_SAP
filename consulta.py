import requests
import openpyxl
import time

# Função para consultar dados do CNPJ
def consultar_dados_cnpj(cnpj):
    url = f'https://publica.cnpj.ws/cnpj/{cnpj}'
    response = requests.get(url)

    if response.status_code == 200:
        dados = response.json()
        estabelecimento = dados.get('estabelecimento', {})
        inscricoes_estaduais = estabelecimento.get('inscricoes_estaduais', [])
        uf = estabelecimento.get('estado', {}).get('sigla')

        inscricao_estadual = None
        for ie in inscricoes_estaduais:
            if ie.get('estado', {}).get('sigla') == uf:
                inscricao_estadual = ie.get('inscricao_estadual')
                break

        resultado = {
            'razao_social': dados.get('razao_social'),
            'logradouro': f"{estabelecimento.get('tipo_logradouro', '')} {estabelecimento.get('logradouro', '')}".strip(),
            'numero': estabelecimento.get('numero'),
            'bairro': estabelecimento.get('bairro'),
            'uf': uf,
            'cep': estabelecimento.get('cep'),
            'municipio': estabelecimento.get('cidade', {}).get('nome'),
            'inscricao_estadual': inscricao_estadual
        }
        return resultado
    else:
        print(f'Erro ao consultar CNPJ {cnpj}: {response.status_code}')
        return None

# Abrindo a planilha
arquivo = 'teste.xlsx'
wb = openpyxl.load_workbook(arquivo)
planilha = wb.active

for linha in range(2, planilha.max_row + 1):
    cnpj = planilha.cell(row=linha, column=1).value
    if not cnpj:
        continue

    cnpj_limpo = cnpj.replace('.', '').replace('/', '').replace('-', '').strip()
    print(f'Consultando CNPJ: {cnpj_limpo}')

    dados = consultar_dados_cnpj(cnpj_limpo)
    if dados:
        planilha.cell(row=linha, column=2).value = dados['inscricao_estadual']
        planilha.cell(row=linha, column=3).value = dados['razao_social']
        planilha.cell(row=linha, column=4).value = dados['logradouro']
        planilha.cell(row=linha, column=5).value = dados['numero']
        planilha.cell(row=linha, column=6).value = dados['bairro']
        planilha.cell(row=linha, column=7).value = dados['uf']
        planilha.cell(row=linha, column=8).value = dados['cep']
        planilha.cell(row=linha, column=9).value = dados['municipio']

        wb.save(arquivo)
        print(f'Dados preenchidos para CNPJ {cnpj_limpo}')

    
    
    time.sleep(20)  # Respeitar limite da API gratuita

print('Consulta concluída e planilha atualizada.')