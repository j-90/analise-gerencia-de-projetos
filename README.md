# 📊 Análise de Gerência de Projetos — ETL + Power BI

> Pipeline de ETL em Python para transformação e enriquecimento de dados de projetos, integrado a um dashboard interativo no Power BI.

---

## 📋 Sumário

- [Visão Geral](#visão-geral)
- [Demonstração](#demonstração)
- [Arquitetura do Projeto](#arquitetura-do-projeto)
- [Estrutura dos Dados](#estrutura-dos-dados)
- [Pré-requisitos](#pré-requisitos)
- [Como Executar](#como-executar)
- [Detalhes das Transformações](#detalhes-das-transformações)
- [Dashboard Power BI](#dashboard-power-bi)
- [Autor](#autor)

---

## Visão Geral

Este projeto realiza um processo completo de **ETL (Extract, Transform, Load)** sobre dados de gerenciamento de projetos armazenados em Excel, gerando uma base estruturada e normalizada para análise no Power BI.

O pipeline automatiza:
- A **normalização** da aba de equipe (de colunas por cargo para linhas)
- O **enriquecimento** do cronograma com status dinâmico e duração dos projetos
- A **criação de tabelas dimensão** de gerentes e cargos/valores
- A **integração de tudo** em um único dashboard analítico no Power BI

---

## Demonstração

> 📁 Arquivo Power BI: `analise-de-gerencia-de-projetos.pbix`

O dashboard cobre métricas como:
- Distribuição de horas por cargo e projeto
- Status dos projetos (A iniciar / Em andamento / Concluído)
- Custo e receita por projeto e gerente
- Duração dos projetos em dias

---

## Arquitetura do Projeto

```
📦 projeto/
├── etl_data.py                              # Script principal de ETL
├── analise-de-gerencia-de-projetos.pbix     # Dashboard Power BI
├── README.md                                # Documentação
└── base-de-dados-gerencia-de-projetos.xlsx
```

**Fluxo do pipeline:**

```
Excel (raw)
    │
    ├── Aba: Equipe       ──► melt + merge gerentes ──► Equipe (normalizada)
    ├── Aba: Cronograma   ──► status + duração       ──► Cronograma (enriquecido)
    │
    ├── [criada] Gerentes          (dimensão)
    └── [criada] Cargos e valores  (dimensão)
                │
                ▼
         Excel (transformado)
                │
                ▼
         Power BI Dashboard
```

---

## Estrutura dos Dados

### Dimensões Criadas pelo ETL

#### `Gerentes`
| ID Gerente | Gerente   |
|:----------:|-----------|
| 1          | Alexandre |
| 2          | Bianca    |
| 3          | Claudia   |
| 4          | Luis      |
| 5          | Rodrigo   |

#### `Cargos e Valores`
| Cargo               | Valor cobrado ao cliente (R$) | Valor pago (R$) |
|---------------------|:-----------------------------:|:---------------:|
| Gerente de Projeto  | 100                           | 100             |
| Coordenador         | 40                            | 30              |
| Profissional Sênior | 20                            | 18              |
| Profissional Pleno  | 18                            | 16              |
| Profissional Júnior | 12                            | 14              |

### Estrutura das Abas Transformadas

#### `Equipe` (após transformação)
| Coluna     | Tipo    | Descrição                                |
|------------|---------|------------------------------------------|
| Projeto    | string  | Nome formatado do projeto (ex: Projeto 1)|
| Cargo      | string  | Tipo do profissional alocado             |
| Horas      | int     | Horas alocadas (0 é removido)            |
| ID Gerente | int     | Chave FK para a tabela Gerentes          |

#### `Cronograma` (após enriquecimento)
| Coluna                  | Tipo     | Descrição                                      |
|-------------------------|----------|------------------------------------------------|
| Projeto                 | string   | Nome formatado do projeto                      |
| Data de Início          | datetime | Data de início do projeto                      |
| Data de Término         | datetime | Data de término do projeto                     |
| Status do projeto       | string   | A iniciar / Em andamento / Concluído           |
| Tempo de projeto (dias) | int      | Diferença em dias entre início e término       |

---

## Pré-requisitos

- Python 3.8+
- Bibliotecas:

```bash
pip install pandas openpyxl
```

- O arquivo Excel deve estar disponível no caminho configurado no script.

---

## Como Executar

1. **Clone o repositório:**

```bash
git clone https://github.com/seu-usuario/analise-gerencia-projetos.git
cd analise-gerencia-projetos
```

2. **Instale as dependências:**

```bash
pip install pandas openpyxl
```

3. **Ajuste o caminho do arquivo Excel** em `etl_data.py`:

```python
# Linha ~5 — substitua pelo seu caminho local
df = pd.read_excel(r'SEU_CAMINHO\Teste prático BI analista pleno (base de dados).xlsx')
```

> ⚠️ O mesmo caminho é usado em todas as operações de leitura e escrita. Certifique-se de que o arquivo não está aberto no Excel ao executar o script.

4. **Execute o ETL:**

```bash
python etl_data.py
```

**Saída esperada no terminal:**
```
Aba "Cargos e valores" adicionada com sucesso!
Aba "Gerentes" adicionada com sucesso!
Aba "Equipe" atualizada com sucesso!
Aba "Cronograma" atualizada com sucesso!
```

5. **Abra o Power BI** e atualize a fonte de dados apontando para o arquivo Excel transformado.

---

## Detalhes das Transformações

### Normalização da Aba "Equipe"

A aba original possui colunas separadas por tipo de profissional (`Coordenadores (horas)`, `Profissionais Sêniores (horas)`, etc.). O ETL aplica um **melt** para converter essas colunas em linhas, resultando em uma tabela normalizada com uma linha por profissional por projeto.

Além disso, o script:
- Adiciona **1 linha de Gerente de Projeto** por projeto (com 1 hora fixa)
- Faz o **JOIN com a tabela Gerentes** para obter o `ID Gerente`
- Remove linhas com horas nulas ou zero
- Garante tipos consistentes (`int`) para evitar erros no Power BI

### Enriquecimento do Cronograma

O status do projeto é calculado dinamicamente com base na **data atual do sistema**:

| Condição                                          | Status        |
|---------------------------------------------------|---------------|
| `Data de Início > hoje`                           | A iniciar     |
| `Data de Início ≤ hoje` e `Data de Término > hoje`| Em andamento  |
| `Data de Término ≤ hoje`                          | Concluído     |

O campo `Tempo de projeto (dias)` é calculado como a diferença entre `Data de Término` e `Data de Início`.

### Formatação dos Nomes de Projeto

A função `formatar_projeto()` padroniza os nomes dos projetos, prefixando valores numéricos com `"Projeto "` (ex: `1` → `Projeto 1`), evitando duplicidades na exibição do dashboard.

---

## Dashboard Power BI

O arquivo `.pbix` consome as abas transformadas do Excel e apresenta:

- **Visão de equipe:** alocação de horas por cargo, gerente e projeto
- **Visão financeira:** receita cobrada vs. custo pago por projeto/gerente
- **Visão de cronograma:** status dos projetos, duração e distribuição temporal

---

## Autor

**Jeferson Andrade**  
Analista de Dados 
[![LinkedIn](https://img.shields.io/badge/LinkedIn-0077B5?style=flat&logo=linkedin&logoColor=white)](https://www.linkedin.com/in/jeferson-andrade90/)

