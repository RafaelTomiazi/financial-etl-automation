# Automação de Processos Financeiros com Python

Este projeto consiste em um pipeline de Engenharia de Dados desenvolvido para automatizar a consolidação e auditoria de relatórios financeiros (Commercial Property Reporting).

## 🚀 Funcionalidades

### 1. Builder ETL (`builder_etl.py`)
Responsável pela consolidação de múltiplos arquivos Excel e aplicação de regras de negócio.
- Varredura recursiva de diretórios.
- Consolidação de dados via Pandas.
- Cálculo automático de CapEx (Capital Expenditures) e injeção de linhas sumarizadas.

### 2. Auditor de Data Quality (`auditor_dq.py`)
Ferramenta de validação cruzada para garantir a integridade dos dados.
- Comparação entre dataset processado e fonte original.
- Detecção de divergências centesimais (precisão float).
- Geração automática de relatórios de exceção.

## 🛠️ Tecnologias
- Python 3.x
- Pandas
- OpenPyXL

## ⚙️ Como Executar

Certifique-se de ter o Python instalado. Antes de rodar os scripts, instale as bibliotecas necessárias com o comando abaixo:

```bash
pip install pandas openpyxl


# Para rodar o ETL
python builder_etl.py

# Para rodar a Auditoria
python auditor_dq.py