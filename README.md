# 🏦 Open Extratos v1.0

O **OpenExtratos** é uma aplicação desktop desenvolvida em Python que automatiza a conversão de extratos bancários de diferentes instituições (em formatos como PDF e CSV) para planilhas padronizadas do Excel (`.xlsx`). 

Chega de perder horas formatando textos, removendo o "R$" manualmente ou consertando datas! O OpenExtratos extrai, limpa e gera um Excel pronto para cálculos contábeis e financeiros.

## ✨ Principais Funcionalidades

- **Extração Inteligente:** Lê dados diretamente de PDFs nativos e arquivos CSV de bancos brasileiros.
- **Valores 100% Numéricos:** As exportações para Excel são formatadas com números reais (float) usando a máscara local `#,##0.00`. Nada de valores como texto; as somas e fórmulas funcionam nativamente!
- **Fórmulas Automáticas:** O Excel gerado já inclui totais automáticos (`=SUM()`) no rodapé das colunas de Entrada e Saída.
- **Interface Moderna (Dark/Light):** UI limpa e responsiva construída com `CustomTkinter`.
- **Filtro de Arquivos Condicional:** A interface bloqueia o upload de arquivos incompatíveis (ex: se "Itaú" for selecionado, apenas PDFs podem ser enviados).
- **Gerenciador de Logos dinâmico:** Busca e faz cache das logos dos bancos selecionados em tempo real.

## 💳 Instituições Suportadas (Até o momento)

| Banco / Instituição | Formato Suportado | Status | Observação |
| :--- | :---: | :---: | :--- |
| **Banco Inter** (Conta Corrente) | `.csv` | ✅ Funcionando | Identifica datas, descrições e valores automaticamente. |
| **Banco Inter** (Cartão) | `.pdf` | ✅ Funcionando |
| **Itaú** (Conta Corrente) | `.pdf` | ✅ Funcionando | Lê o layout de tabela quebrada (com `|`) do Itaú. |
| **Mercado Pago** (Cartão) | `.pdf` | 🔜 Em breve | (Leitor experimental incluso no código) |
| **Bradesco** (Conta Corrente) | `.csv` | ✅ Funcionando| Em desenvolvimento |
| **BTG Pactual** (Conta) | A definir | 🔜 Em breve | Em desenvolvimento |

## 🛠️ Tecnologias Utilizadas

- **[Python 3](https://www.python.org/)** - Linguagem base
- **[CustomTkinter](https://customtkinter.tomschimansky.com/)** - Interface Gráfica moderna
- **[pdfplumber](https://github.com/jsvine/pdfplumber)** - Extração de texto de PDFs
- **[OpenPyXL](https://openpyxl.readthedocs.io/)** - Criação e formatação nativa do Excel (`.xlsx`)
- **[Regex (re) e CSV](https://docs.python.org/3/library/re.html)** - Manipulação padrão do Python para limpeza e formatação de strings.

## 🚀 Como instalar e executar localmente

### 1. Pré-requisitos
Certifique-se de ter o Python 3.8+ instalado em sua máquina.
Se for utilizar a engine de OCR no futuro (para PDFs escaneados), será necessário instalar o **Tesseract OCR** no seu sistema operacional.

### 2. Clonando o repositório
```bash
git clone [https://github.com/SEU-USUARIO/ExtratoSync.git](https://github.com/SEU-USUARIO/OpenExtratos.git)
cd OpenExtratos
