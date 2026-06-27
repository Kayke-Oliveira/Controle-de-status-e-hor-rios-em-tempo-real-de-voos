# ✈️ Monitor Automatizado de Malha Aérea (Flight Status Tracker)

## 📋 Descrição do Projeto
Diante da necessidade de monitorar a movimentação, horários e status de voos comerciais de forma eficiente e centralizada, este projeto consiste em um script automatizado em Python que realiza o consumo de dados de voos em tempo real via API, processa essas informações estrategicamente com Pandas e gera um relatório executivo de auditoria formatado diretamente no Excel.

O objetivo principal é eliminar o esforço de busca manual em painéis de aeroportos, fornecendo uma planilha íntegra e padronizada para suporte a tomadas de decisão logísticas, inteligência de mercado ou receptivos de turismo.

## 🛠️ Tecnologias e Bibliotecas Utilizadas
* **Python 3.11+**
* **Pandas**: Motor principal de dados, utilizado para estruturar o JSON bruto em tabelas, realizar a higienização de formatos e aplicar filtros dinâmicos.
* **Requests**: Responsável pela comunicação HTTP estável com os servidores de aviação civil.
* **OpenPyXL**: Utilizado para construir a camada visual do relatório (Design Corporativo Navy/Slate, efeito zebra para leitura confortável e algoritmo de autoajuste de colunas).
* **Python-Dotenv**: Gerenciamento e isolamento seguro de credenciais através de variáveis de ambiente (`.env`), impedindo a exposição de tokens no GitHub.

## ⚙️ Arquitetura do Pipeline (ETL)

O projeto segue rigidamente a arquitetura de engenharia de dados baseada em três etapas:

1. **Extração (E)**: Requisição via API externa para capturar os últimos 20 voos previstos/realizados a partir de um aeroporto de origem específico (ex: GRU - Guarulhos).
2. **Transformação (T)**: Filtragem e tratamento dos dados brutos com Pandas. Converte strings de data/hora complexas de sistema no formato brasileiro padrão (`DD/MM/AAAA HH:MM`), isola os registros mais relevantes e enriquece a tabela com metadados de auditoria (`data_consulta`).
3. **Carga (C)**: Gravação da tabela tratada em um arquivo `.xlsx` utilizando manipulação de estilos célula a célula para garantir um padrão visual executivo.

## 💼 Casos de Uso e Utilidade Prática
* **Logística de Receptivo (Turismo/Eventos)**: Automação do monitoramento de pousos para coordenar equipes de motoristas e traslados em aeroportos de forma preditiva.
* **Auditoria de Operações**: Geração de históricos de pontualidade e status de voos (`scheduled`, `active`, `landed`) de companhias parceiras.
* **Produtividade**: Redução de tempo operacional ao consolidar dados públicos dispersos em um relatório limpo de um segundo para o outro.

## 🚀 Como Executar o Projeto

### 1. Pré-requisitos
Certifique-se de ter o Git e o Python instalados na sua máquina.

### 2. Clonar o Repositório
```bash
git clone [https://github.com/SEU_USUARIO/NOME_DO_REPOSITORIO.git](https://github.com/SEU_USUARIO/NOME_DO_REPOSITORIO.git)
cd NOME_DO_REPOSITORIO

### 3. Configurar o Ambiente e Instalar Dependências
```bash
python -m venv .venv
# Ativar no Windows:
.venv\Scripts\activate

pip install -r requirements.txt

### 4. Configurar a Chave da API
Crie um arquivo .env na raiz do projeto e insira suas credenciais da Aviationstack:
> AVIATIONSTACK_API_KEY=sua_chave_aqui <

### 5. Executar automação
```bash
python controle_e_status_de_voos.py

## Resultado Final:
O script gera a planilha monitoramento_voos.xlsx contendo o status dos voos rastreados, livre de textos cortados (###), com alinhamentos tipográficos corretos por tipo de dado e estilização profissional pronta para apresentação direta a diretores ou clientes.

