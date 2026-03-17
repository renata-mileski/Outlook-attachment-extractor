import win32com.client
import os
from dotenv import load_dotenv

# Carrega as configurações do arquivo .env (que deve ser ignorado pelo Git)
load_dotenv()

# --- CONFIGURAÇÕES VIA VARIÁVEIS DE AMBIENTE ---
# Aqui o Python busca o que você escreveu no .env
destinatario_alvo = os.getenv("EMAIL_ALVO")
pasta_destino = os.getenv("PASTA_DESTINO")

if not os.path.exists(pasta_destino):
    os.makedirs(pasta_destino)

def extrair_historico_longo():
    try:
        if not destinatario_alvo:
            print("Erro: Verifique se o arquivo .env está configurado corretamente.")
            return

        # Conecta ao Outlook Clássico
        outlook = win32com.client.dynamic.Dispatch("Outlook.Application").GetNamespace("MAPI")
        inbox = outlook.GetDefaultFolder(6) 
        
        # Filtro de busca para o destinatário
        filtro = f"@SQL=\"http://schemas.microsoft.com/mapi/proptag/0x0E04001E\" LIKE '%{destinatario_alvo}%'"
        
        print(f"--- Iniciando extração para: {destinatario_alvo} ---")
        mensagens = inbox.Items.Restrict(filtro)
        mensagens.Sort("[ReceivedTime]", True)

        total = mensagens.Count
        print(f"Emails encontrados no banco local: {total}")
        
        contador = 0
        for msg in mensagens:
            try:
                if msg.Attachments.Count > 0:
                    data_email = msg.ReceivedTime.strftime("%Y-%m-%d")
                    
                    for i in range(1, msg.Attachments.Count + 1):
                        anexo = msg.Attachments.Item(i)
                        nome_original = anexo.FileName
                        
                        extensoes_validas = ('.pdf', '.docx', '.xlsx', '.zip')
                        if nome_original.lower().endswith(extensoes_validas):
                            nome_final = f"{data_email}_{nome_original}"
                            caminho = os.path.join(pasta_destino, nome_final)
                            
                            anexo.SaveAsFile(caminho)
                            print(f"   💾 Salvo: {nome_final}")
                            contador += 1
            except:
                continue

        print(f"\n✅ Finalizado! {contador} arquivos processados.")

    except Exception as e:
        print(f"Erro ao acessar o Outlook: {e}")

if __name__ == "__main__":
    extrair_historico_longo()