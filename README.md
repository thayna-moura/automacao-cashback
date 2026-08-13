# 💰 Automação Cashback

Sistema de automação para processamento mensal de verbas de cashback, 
integrando Excel, CSVs e Outlook.

## 📸 Capturas de tela

![Tela Principal](assets/tela_principal.png)

> Interface principal com seleção de diretórios, controle de etapas, barra de progresso e terminal de execução em tempo real.

![Menu de Configuração](assets/tela_config.png)

> Janela de configurações para definir e-mail do remetente e selecionar quais etapas serão executadas.

---

## 🚀 Funcionalidades

- **Parte 1 – Atualização da Base de Faturamento**: Lê CSVs exportados do sistema e popula a planilha base com os dados de vendas do mês.
- **Parte 2 – Atualização da Base de Devolução**: Processa CSVs de devoluções e integra à base principal, calculando o faturamento líquido.
- **Parte 3 – Geração de Relatórios e E‑mails**: Geração de relatórios individuais em Excel para cada cliente e gera rascunhos de e‑mail no Outlook com os anexos personalizados.

### Diferenciais técnicos

- Interface gráfica moderna e responsiva com `customtkinter` no tema escuro.
- Execução em thread separada, permitindo **pausar**, **parar** e acompanhar o progresso em tempo real.
- Sistema de **repescagem inteligente** em caso de falhas que permite tentar novamente apenas os itens que falharam.
- Tratamento de arquivos bloqueados e processos Excel residuais.
- Geração de logs detalhados para auditoria e troubleshooting.
- Dados 100% fictícios no exemplo, seguindo boas práticas de LGPD.

---

## 📋 Pré-requisitos

- Windows 10/11
- Microsoft Excel instalado
- Microsoft Outlook instalado e configurado com uma conta de e‑mail
- Python 3.8+

---

## 🚀 Instalação

1. Clone este repositório ou baixe os arquivos:
   ```bash
   git clone https://github.com/thayna-moura/automacao-cashback.git
   cd automacao-cashback
   ```

2. Crie um ambiente virtual (recomendado) e ative‑o:
   ```bash
   python -m venv venv
   venv\Scripts\activate  # Windows
   ```

3. Instale as dependências:
   ```bash
   pip install -r requirements.txt
   ```

4. Gere dados fictícios para teste:
   ```bash
   python gerar_dados_ficticios.py
   ```
   Isso criará a pasta `dados_exemplo` com toda a estrutura necessária.

---

## 📂 Estrutura de diretórios esperada

O programa espera que os arquivos de entrada estejam organizados assim:

```
RAIZ/
├── main.py
├── gerar_dados_ficticios.py
├── requirements.txt
└── dados_exemplo/
    ├── verbas/                    ← selecionar como "Pasta do Arquivo Base"
    │   ├── base_template.xlsx
    │   ├── relatorio_base.xlsx
    │   └── Julho 2026/            ← pasta gerada automaticamente
    │       ├── ENVIO E-MAIL/
    │       └── REGISTRO_EXECUCAO/
    └── csv/                       ← selecionar como "Pasta dos CSVs"
        ├── faturamento até DD.MM.AAAA.csv
        └── devolucao até DD.MM.AAAA.csv
```

---

## 🖥️ Como usar

1. Execute o programa:
   ```bash
   python main.py
   ```

2. Na janela principal:
   - Clique em **Selecionar** na seção "Pasta do Arquivo Base" e escolha `dados_exemplo/verbas`
   - Clique em **Selecionar** na seção "Pasta dos CSVs" e escolha `dados_exemplo/csv`

3. Clique em **Configurações** para:
   - Definir o e-mail do remetente (será incluído em cópia nos e-mails)
   - Ativar/desativar as etapas desejadas (Partes 1, 2 e/ou 3)

4. Clique em **INICIAR** e acompanhe o progresso no terminal.

5. Ao final:
   - Os relatórios individuais estarão em `dados_exemplo/verbas/Julho 2026/ENVIO E-MAIL/`
   - Os rascunhos de e-mail estarão salvos no Outlook
   - O log completo estará em `REGISTRO_EXECUCAO/`

6. Se houver falhas, uma janela de relatório permitirá **tentar novamente** apenas os itens com erro.

---

## 🛠️ Tecnologias utilizadas

- [Python 3](https://www.python.org/) – linguagem principal
- [customtkinter](https://github.com/TomSchimansky/CustomTkinter) – interface gráfica moderna
- [pandas](https://pandas.pydata.org/) – manipulação e análise de dados
- [openpyxl](https://openpyxl.readthedocs.io/) – leitura/escrita de arquivos Excel
- [pywin32](https://github.com/mhammond/pywin32) – automação COM (Excel e Outlook)
- [threading](https://docs.python.org/3/library/threading.html) – execução em paralelo

---

## ⚠️ Observações importantes

### Sobre a automação do Excel
O comando `taskkill /f /im excel.exe` é utilizado como *workaround* para fechar processos Excel travados em ambientes de produção. Em um cenário ideal, a aplicação encerraria os processos adequadamente via `excel.Quit()`, mas essa medida de segurança previne arquivos bloqueados.

### Sobre os dados
Todos os dados contidos em `dados_exemplo` são **100% fictícios** e servem apenas para demonstração técnica. Não há qualquer informação real de clientes, valores ou transações.

### Origem do projeto
Este projeto foi originalmente desenvolvido para atender necessidades reais de uma empresa, mas foi completamente adaptado e generalizado para compor este portfólio, sem expor nenhuma informação confidencial ou proprietária.

---

## 📄 Licença

Este projeto está sob a licença MIT. Sinta‑se livre para usar, modificar e compartilhar.

```
MIT License

Copyright (c) 2026 Thayná Moura

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

---

**Desenvolvido por Thayná Moura**  
🔗 [github.com/thayna-moura](https://github.com/thayna-moura) 
📧 thaynafrmoura@gmail.com