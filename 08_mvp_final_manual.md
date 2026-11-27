# Documentação Final do MVP e Manual do Usuário — Schulz S.A.

- **Unidade Curricular:** Projeto Aplicado I  
- **Empresa Parceira:** Schulz S.A.  
- **Entrega:** AV 04 — Finalização da Construção do MVP e Geração do Executável  
- **Docentes:** Prof. MSc. Hugo Menezes Barra e Prof. Rodrigo Losina  
- **Repositório GitHub:** https://github.com/rudsonfrazao-creator/schulz-certificados-calibracao  
- **Equipe:**  
  - Rudson Thiago Gomes Frazão  
  - Vinícius Almeida da Rosa  
  - Vitor Eduardo Alves Vicente  
  - Yuri Scheffer Pereira Meneghini  
  - Wilbert Zeni da Silva  

---

## 1. Arquitetura Final Integrada (Fluxo Ponta a Ponta)

A solução consolidada elimina o processamento manual de planilhas e a dependência de execução via terminal ou IDE pelos técnicos de metrologia da Schulz S.A., operando em quatro camadas integradas:

```text
[Planilha Bruta (.xlsx / .csv)]
        │
        ▼
[1. Módulo de Ingestão e Saneamento (ETL)]
  ├── Remoção de registros nulos e caracteres inválidos (Regex)
  ├── Padronização de texto (CAIXA ALTA) e separadores decimais
  └── Cálculo metrológico: Erro = |Valor Medido - Valor Nominal|
        │
        ▼
[2. Persistência Relacional (SQLite: schulz_metrologia.db)]
  ├── Tabela `tecnicos` (id_tecnico, nome, matricula)
  ├── Tabela `equipamentos` (id_equipamento, tag, descricao, fabricante, tolerancia_max)
  └── Tabela `medicoes` (id_medicao, FKs, nominal, medido, erro, status, data_calibracao)
        │
        ▼
[3. Motor de Consulta Relacional (INNER JOIN)]
  └── Cruza equipamento + técnico + resultado da medição (APROVADO / REPROVADO)
        │
        ▼
[4. Emissão de Certificados e Interface Executável (.exe)]
  └── Geração automática dos certificados individuais em `certificados_emitidos/`
