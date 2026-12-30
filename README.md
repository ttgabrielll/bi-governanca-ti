# BI de Governança de TI

Painel em **Power BI** que reúne em um só lugar os ativos, contratos e custos de TI: equipamentos, telefonia, links, licenças, ativos de rede, ramais, locações e repasses.

**Versão 1.0.2026** · [Baixar o `.pbix`](../../releases/tag/v1.0.2026)

> **Todos os dados são fictícios.** Este repositório é uma versão de demonstração de um painel criado para uso corporativo. Pessoas, empresas, unidades, fornecedores, números e valores foram gerados por script. Qualquer semelhança é coincidência.

![Página de equipamentos](imagens/1-equipamentos.png)

## O problema

Informações de TI costumam ficar espalhadas em planilhas: quem usa qual equipamento, quanto custam as licenças, quais linhas e links estão ativos. O painel junta tudo e responde perguntas como:

- Quanto a TI custa por empresa, unidade e setor?
- Quais recursos cada colaborador usa e quanto eles custam?
- Quantas licenças existem, de que tipo e em quais setores?
- Quais equipamentos foram trocados, alugados ou devolvidos?

## Páginas

| Página | O que mostra |
|---|---|
| Equipamentos | Quantidade e valor por item, setor, empresa e unidade |
| Aparelhos e Linha | Linhas ativas e custo mensal por operadora e empresa |
| Links | Custo por provedor e banda total contratada |
| Perfil | Recursos e custos de TI de cada colaborador |
| Ativos de Rede | Inventário por unidade, com árvore de decomposição |
| Licenças | Office, Power BI e SAP por tipo, setor e colaborador |
| Ramais | Ramais digitais e físicos |
| Alugados | Equipamentos locados, fornecedores, seguro e contratos |
| Repasse de Equipamentos | Histórico de trocas e aquisições |

<details>
<summary>Ver as outras páginas</summary>

![Aparelhos e Linha](imagens/2-aparelhos-e-linha.png)
![Links](imagens/3-links.png)
![Perfil](imagens/4-perfil.png)
![Ativos de Rede](imagens/5-ativos-de-rede.png)
![Licenças](imagens/6-licencas.png)
![Ramais](imagens/7-ramais.png)
![Alugados](imagens/8-alugados.png)
![Repasse de Equipamentos](imagens/9-repasse.png)

</details>

## Destaques técnicos

- **59 medidas DAX**, organizadas em tabelas por tema
- **Cartões em HTML e CSS gerados por DAX**, com detalhes que abrem ao clicar
- **Títulos dinâmicos**, que mudam conforme o filtro
- **Indicadores (bookmarks)** para alternar visões e limpar filtros
- **Power Query com caminho parametrizado** e remoção de linhas vazias
- **Relacionamento por ID do colaborador**, para não misturar pessoas com o mesmo nome
- **Formato PBIP**, com modelo e relatório em texto, fácil de versionar no Git

Exemplo: a medida que soma a banda contratada e escolhe a unidade de exibição.

```dax
Capacidade Dinamica =
VAR ValorMbps = [Soma Velocidade Mbps]
VAR ValorGbps = ROUND ( DIVIDE ( ValorMbps, 1000 ), 2 )
RETURN
    SWITCH (
        TRUE (),
        ISBLANK ( ValorMbps ) || ValorMbps = 0, "Não Estimada",
        ValorMbps >= 1000, FORMAT ( ValorGbps, "0.##" ) & " Gbps",
        FORMAT ( ValorMbps, "#,##0", "pt-BR" ) & " Mbps"
    )
```

*Versão resumida. A completa está no modelo.*

## Modelo de dados

```mermaid
erDiagram
    LICENCAS ||--|| PERFIL_DO_COLABORADOR : "ID Colaborador"
    PERFIL_DO_COLABORADOR ||--o| APARELHOS_E_LINHA : "ID Colaborador"
    LICENCAS ||--o{ LICENCAS_POR_CATEGORIA : "tabela calculada"
```

As tabelas Equipamentos, Links, Ativos de Rede, Ramais, Equipamentos Alugados e Troca de Equipamentos são independentes, e cada uma alimenta a sua página.

## Como abrir

**Mais simples:** baixe o `.pbix` na [release](../../releases/tag/v1.0.2026) e abra no Power BI Desktop. Os dados já estão carregados.

**Pelo projeto:**

1. Clone o repositório.
2. Abra `powerbi/Governanca_TI.pbip` no Power BI Desktop.
3. Em *Transformar dados > Editar parâmetros*, aponte `CaminhoDados` para `dados/Ativos_TI_ficticio.xlsx`.
4. Clique em *Atualizar*.

Para gerar a base de novo:

```bash
pip install -r scripts/requirements.txt
python scripts/gerar_dados_ficticios.py
```

## Estrutura

```
dados/      base Excel fictícia
imagens/    capturas do painel
powerbi/    projeto Power BI (PBIP)
scripts/    gerador dos dados fictícios
```

## Próximos passos

- [ ] Separar custo fixo e custo mensal em todos os totais
- [ ] Criar dimensões de empresa, unidade e setor, com filtros válidos em todas as páginas
- [ ] Destacar licenças sem uso recente
- [ ] Acompanhar a evolução mensal dos custos

## Autor

**Gabriel Ferraz** · [LinkedIn](https://www.linkedin.com/in/gabriel-henrique-duarte-ferraz-399b19423) · [GitHub](https://github.com/ttgabrielll)
