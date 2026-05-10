import pandas as pd
from docxtpl import DocxTemplate
import os
import io

# --- 1. CONFIGURAÇÕES ---
NOME_TEMPLATE = 'Modelo.docx' 
NOME_SAIDA = 'orcamento_final_cliente.docx' 
NOME_ARQUIVO_EXCEL = 'tabela.xlsx'
NOME_ABA = 'Sheet1' 

# 🆕 NOVO: Definindo o percentual de desconto a ser aplicado (Ex: 10% = 0.10)
DESCONTO_PERCENTUAL = 0.10 

# --- 2. DADOS FIXOS E CABEÇALHO DO ORÇAMENTO ---
contexto_base = {
    'numero_orcamento': 'ORC-2025-001',
    'data_emissao': '29 de Novembro de 2025',
    'nome_cliente': 'Carolina Silva',
    'contato': '48 99978-4841',
    'texto_obs': 'Este orçamento hjkjhkor 30 dias a partir da data de emissão.',
    'criador_orcamento': 'Wilmar ´´[~klçkliretor Comercial',
    'endereco_cliente': 'Av. das Nações, 1klçlkçlkçlkçlkçklolis - SC, 88015-200',
}

# --- 3. LISTA DE ITENS DESEJADOS NO ORÇAMENTO ---
LISTA_DE_PEDIDOS = [
    { 'cod_item': 154, 'qtd_pedida': 7 }, 
    { 'cod_item': 985, 'qtd_pedida': 15 }, 
    { 'cod_item': 475, 'qtd_pedida': 21 }, 
    { 'cod_item': 159, 'qtd_pedida': 21 }
]

# --- 4. FUNÇÃO AUXILIAR DE FORMATAÇÃO DE MOEDA ---
def formatar_moeda(valor: float) -> str:
    """Formata um valor float para o padrão monetário brasileiro (R$ X.XXX,XX)."""
    # Usa a formatação local para garantir separadores corretos
    return f"R$ {valor:,.2f}".replace('.', '#').replace(',', '.').replace('#', ',')

# --- 5. FUNÇÃO PARA PUXAR, CALCULAR E CONVERTER DADOS DO EXCEL ---
# A função processar_itens agora retorna o valor total NUMÉRICO (float) e a lista de itens formatada.
def processar_itens(caminho_excel, nome_aba, lista_pedidos):
    """Lê o Excel, calcula totais dos pedidos e formata para o template."""
    try:
        df = pd.read_excel(caminho_excel, sheet_name=nome_aba)
        
        # Garante que 'cod' (do Excel) seja tratado como 'cod_item' e limpa espaços
        df.rename(columns={'cod': 'cod_item'}, inplace=True)
        df['cod_item'] = df['cod_item'].astype(str).str.strip()
        
        lista_itens_convertida = []
        subtotal_numerico = 0.0 # Renomeado para maior clareza
        
        # Processa cada item pedido pelo cliente
        for pedido in lista_pedidos:
            cod = str(pedido['cod_item']).strip()
            qtd = pedido['qtd_pedida']
            
            # Filtra o DataFrame pela coluna 'cod_item'
            item_df = df[df['cod_item'] == cod]
            
            if not item_df.empty:
                item = item_df.iloc[0]
                vl_unit = item['vl_unit']
                
                # Cálculo do valor total do item
                vl_total_item = vl_unit * qtd
                subtotal_numerico += vl_total_item # Acumula o subtotal
                
                # Prepara o dicionário formatado para o docxtpl.
                lista_itens_convertida.append({
                    'cod': cod, 
                    'descritivo': item['descritivo'],
                    'qtd': qtd,
                    'vl_unit': formatar_moeda(vl_unit), 
                    'vl_total': formatar_moeda(vl_total_item), 
                })
            else:
                print(f"⚠️ AVISO: Item com código {cod} não encontrado no Excel e foi ignorado.")
                
        
        print(f"✅ {len(lista_itens_convertida)} itens processados. Subtotal Numérico: {subtotal_numerico:.2f}")
        
        # Retorna a lista e o subtotal NUMÉRICO (não formatado)
        return lista_itens_convertida, subtotal_numerico

    except KeyError as e:
        print(f"❌ ERRO: Coluna {e} não encontrada. Verifique se os cabeçalhos do Excel são: 'cod', 'descritivo', 'vl_unit'.")
        return None, None
    except FileNotFoundError:
        print(f"❌ ERRO: Arquivo Excel '{caminho_excel}' não encontrado. Certifique-se de que ele existe na mesma pasta.")
        return None, None
    except Exception as e:
        print(f"❌ Ocorreu um erro ao processar o Excel: {e}")
        return None, None

# --- 6. FUNÇÃO PARA GERAR O DOCUMENTO ---
def gerar_documento(template_path, output_path, dados):
    """Carrega o template, renderiza com os dados e salva o novo arquivo."""
    if not os.path.exists(template_path):
        print(f"❌ ERRO: O arquivo de template '{template_path}' não foi encontrado.")
        print("Crie um template DOCX usando tags Jinja2 como {{ nome_cliente }}, {{ total_final }} e a tabela de looping {% tr for item in lista_itens %}{{ item.descritivo }}{% tr endfor %}.")
        return
        
    try:
        doc = DocxTemplate(template_path)
        doc.render(dados)
        doc.save(output_path)
        print(f"✅ Documento gerado com sucesso! Arquivo salvo como: {output_path}")

    except Exception as e:
        print(f"❌ Ocorreu um erro durante a geração do documento: {e}")

# --- 7. EXECUÇÃO PRINCIPAL ---
if __name__ == "__main__":
    
    # Passo 1: Puxa, calcula e converte os itens
    # A função retorna a lista de itens (formatada) e o subtotal (NUMÉRICO)
    lista_itens_excel, subtotal_numerico = processar_itens(NOME_ARQUIVO_EXCEL, NOME_ABA, LISTA_DE_PEDIDOS)
    
    if lista_itens_excel is not None:
        
        # --- Cálculo de Desconto e Total Final ---
        desconto_valor_numerico = subtotal_numerico * DESCONTO_PERCENTUAL
        total_final_numerico = subtotal_numerico - desconto_valor_numerico
        
        # --- Formatação para o Documento ---
        subtotal_formatado = formatar_moeda(subtotal_numerico)
        desconto_formatado = formatar_moeda(desconto_valor_numerico)
        total_final_formatado = formatar_moeda(total_final_numerico)
        
        # Passo 2: Cria o contexto final e injeta os dados
        contexto_final = contexto_base.copy()
        
        # Injeta a lista de itens
        contexto_final['lista_itens'] = lista_itens_excel
        
        # Injeta os campos de total (AGORA CALCULADOS E FORMATADOS)
        contexto_final['sub_total'] = subtotal_formatado 
        contexto_final['desconto'] = desconto_formatado 
        contexto_final['total_final'] = total_final_formatado 
        
        # Passo 3: Gera o documento
        gerar_documento(NOME_TEMPLATE, NOME_SAIDA, contexto_final)