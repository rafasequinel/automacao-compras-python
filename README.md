# Automação de Fluxo de Compras e Governança de Dados (Python + SQL)

Aplicação desenvolvida em **Python** e **SQL** para eliminar gargalos operacionais no processo de suprimentos, estruturando desde a solicitação de compras e equalização de orçamentos até o armazenamento histórico e rastreável das informações.

---

## 🎯 O Problema Resolvido
Em operações de compras e suprimentos, é comum que solicitações, cotações de fornecedores e aprovações fiquem dispersas em e-mails, mensagens e planilhas isoladas. Esse cenário gera retrabalho na comparação de orçamentos, perda de histórico de preços e falta de visibilidade para auditoria e tomada de decisão.

## ⚙️ Como a Solução Funciona
A arquitetura do projeto é dividida em dois módulos principais:
* **Interface e Automação (`main.py`):** executa a interface da aplicação e automatiza o registro do fluxo de compras, padronizando a entrada de dados e agilizando a comparação de orçamentos (equalização de propostas).
* **Persistência e Governança (`banco_de_dados.py`):** a cada novo fluxo gerado, o sistema estrutura e alimenta automaticamente um **banco de dados relacional em SQL**, centralizando todos os dados daquela compra (itens, fornecedores, valores, condições e histórico) para consultas futuras e geração de indicadores.

## 🔄 Escalabilidade e Adaptação
Embora desenhado inicialmente para o fluxo de compras e cotações, o núcleo da aplicação (interface de entrada + automação em Python + modelagem relacional em SQL) possui arquitetura modular e pode ser facilmente adaptado para outras frentes operacionais, como:
* **Controle de Estoque:** registro de entradas, saídas, giro e acuracidade de inventário.
* **Almoxarifado:** rastreabilidade de requisições internas, controle de entregas e níveis mínimos.
* **Cadeia de Suprimentos (Supply Chain):** acompanhamento de *lead time*, consolidação de dados entre setores e base estruturada para relatórios de BI.

## 🛠️ Tecnologias Utilizadas
* **Python:** lógica de negócio, automação de rotinas e interface da aplicação.
* **SQL (SQLite):** modelagem relacional, armazenamento estruturado e rastreabilidade dos dados.
