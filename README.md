📧 Outlook Attachment Extractor (Legacy Automation)
Este projeto foi desenvolvido para resolver um problema real de gestão documental: a extração massiva de boletos e documentos PDF de históricos de e-mail (Outlook Desktop).

🚀 Motivação
Muitas vezes, clientes ou fornecedores enviam documentos recorrentes que ficam perdidos em anos de histórico. Este script automatiza a varredura e organização desses arquivos, economizando horas de busca manual.

🛠️ Tecnologias
Python 3.x

PyWin32: Interface MAPI para comunicação direta com o Outlook Desktop (Versão Clássica).

Python-dotenv: Gerenciamento de variáveis de ambiente para segurança de dados.

📊 Funcionalidades
Filtro por destinatário específico via query SQL/MAPI.

Download retroativo de até 5 anos de histórico (dependendo do cache do Outlook).

Filtro inteligente de extensões (foco em .pdf, .xlsx).

Renomeação automática dos arquivos com a data de recebimento (AAAA-MM-DD_Nome.pdf).

🔒 Segurança
O script utiliza variáveis de ambiente para o e-mail alvo e pastas locais, garantindo que dados sensíveis não sejam expostos no código-fonte.

⚙️ Como Executar
Clone o repositório para sua máquina local.

Crie um arquivo .env na raiz do projeto e configure as variáveis: EMAIL_ALVO e PASTA_DESTINO.

Instale as dependências: pip install pywin32 python-dotenv.

Certifique-se de que o Outlook Clássico esteja instalado e configurado no Windows.

Execute o script: python extrator_anexos.py.


---

📧 Outlook Attachment Extractor (Legacy Automation)
This project was developed to solve a real-world document management problem: the massive extraction of invoices and PDF documents from email histories (Outlook Desktop).

🚀 Motivation
Often, clients or suppliers send recurring documents that get lost in years of history. This script automates the scanning and organization of these files, saving hours of manual searching.

🛠️ Technologies
Python 3.x

PyWin32: MAPI interface for direct communication with Outlook Desktop (Classic Version).

Python-dotenv: Environment variable management for data security.

📊 Features
Specific recipient filtering via SQL/MAPI query.

Retroactive download of up to 5 years of history (depending on Outlook cache).

Intelligent extension filtering (focus on .pdf, .xlsx).

Automatic file renaming with the received date (YYYY-MM-DD_Name.pdf).

🔒 Security
The script uses environment variables for the target email and local folders, ensuring that sensitive data is not exposed in the source code.

⚙️ How to Run
Clone the repository to your local machine.

Create a .env file in the project root and configure the variables: EMAIL_ALVO and PASTA_DESTINO.

Install the required dependencies: pip install pywin32 python-dotenv.

Ensure that Classic Outlook is installed and configured on Windows.

Run the main script: python extrator_anexos.py.