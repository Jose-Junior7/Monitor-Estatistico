<p align="center">
  <img src="assets/banner.svg" alt="Monitor Estatístico" width="100%">
</p>

<p align="center">
  <img alt="Python 3.8+" src="https://img.shields.io/badge/python-3.8%2B-0f6cbd?style=flat-square">
  <img alt="Sem dependências" src="https://img.shields.io/badge/depend%C3%AAncias-nenhuma-1b2838?style=flat-square">
  <img alt="Licença MIT" src="https://img.shields.io/badge/licen%C3%A7a-MIT-107c10?style=flat-square">
</p>

**Monitor Estatístico** acompanha os números da sua empresa e explica o que eles significam, **em português simples**.
Você cadastra indicadores ou importa uma planilha; o app mostra o que está bom, o que preocupa e gera o relatório pronto em
**Excel, Power BI, Word ou HTML**.

Não precisa entender de estatística: onde aparece um termo técnico, há uma explicação ao passar o mouse, um botão
**?** e uma aba de **Ajuda** com guia rápido e glossário.

---

## Começando

```bash
python monitor_estatistico.py
```

1. **Crie sua conta** e informe o setor. O app sugere os indicadores típicos do ramo.
2. **Traga seus dados** em *Planilhas*: importe CSV, Excel ou JSON (`Ctrl+I`), cole células copiadas do Excel ou baixe a planilha modelo.
3. **Leia o Painel**: a primeira linha já diz se está tudo em ordem ou o que precisa de atenção.
4. **Gere o relatório** em *Relatórios*.

> Requisito: Python 3.8 ou superior com Tkinter (já vem no instalador oficial para Windows e macOS;
> no Linux, `sudo apt install python3-tk`). Não há `pip install`.

---

## O que ele faz

| Aba | Para que serve |
|---|---|
| **Painel** | Resumo em uma frase, números-chave, metas, alertas por gravidade e “o que os números dizem”. |
| **Indicadores** | Cartões com valor atual, variação, meta e selo de situação (*Meta batida*, *Quase lá*, *Abaixo da meta*). Busca e filtro por categoria. |
| **Gráficos** | Evolução do indicador com a faixa normal, pontos fora do normal e estimativa dos próximos dias, mais um texto em português explicando o que está acontecendo. |
| **Planilhas** | Importa CSV, TXT, JSON e XLSX. Mostra a qualidade de cada coluna, agrupa e soma, trata duplicadas, vazios e erros, descobre relações entre colunas e transforma colunas em indicadores (por dia, semana ou mês, ou um indicador por região, produto etc.). |
| **Alertas** | Limites que você define, valores fora do normal, tendências e sequências. A sensibilidade é ajustável. Também avisa quando os dados pararam de ser lançados. |
| **Relatórios** | Excel, Power BI, Word, HTML interativo, JSON e CSV. |
| **Ajustes** | Empresa, conta, tema claro/escuro, sensibilidade dos alertas, backup e restauração. |
| **Ajuda** | Guia rápido e glossário sem jargão. |

### O que os números dizem

O app lê indicadores e planilhas e escreve conclusões como: *“Vendas está em 81% da meta”*, *“sem novas medições há 9 dias”*,
*“a coluna Valor tem 14% de campos vazios”*, *“Valor e Quantidade têm relação forte”*. Isso aparece no Painel e entra em todos os relatórios.

---

## Relatórios

| Formato | Conteúdo |
|---|---|
| **Excel (.xlsx)** | Abas *Resumo*, *Indicadores* (variação e % da meta são fórmulas), *Graficos* (gráficos nativos do Excel), *Medicoes* (pronto para tabela dinâmica), *Alertas* e uma aba por planilha importada. |
| **Power BI** | Pasta com modelo estrela em CSV (`fato_medicoes`, `fato_alertas`, `dim_indicadores`, `dim_calendario`, `insights` e dados importados), consultas Power Query, medidas DAX e um atalho `.pbids`. |
| **Word (.docx)** | Relatório executivo: resumo, o que os números dizem, indicadores, alertas e planilhas. |
| **HTML interativo** | Painel navegável com abas, filtro por categoria, modo escuro e botão *Imprimir / PDF*. |
| **JSON / CSV** | Para integrar com outros sistemas ou abrir direto no Excel (separador `;`, vírgula decimal). |

### Usando no Power BI

O `.pbix` só pode ser criado pelo próprio Power BI Desktop, então o app entrega o modelo pronto para carregar:

1. Gere o pacote em *Relatórios → Power BI* e abra `abrir_no_power_bi.pbids` (ou, no Power BI: *Obter dados → Pasta*).
2. Crie as relações descritas no `LEIA-ME.txt`.
3. Cole as medidas de `medidas.dax`.

O `.xlsx` gerado também pode ser carregado em *Obter dados → Excel*.

---

## Atalhos

| Tecla | Ação |
|---|---|
| `Ctrl+1` a `Ctrl+8` | Navegar entre as abas |
| `Ctrl+I` | Importar arquivo |
| `Ctrl+T` | Alternar tema claro/escuro |
| `F5` | Atualizar a tela |

Clique no título de qualquer coluna de tabela para ordenar.

---

## Seus dados

Tudo fica no seu computador, em `~/.monitor_estatistico`. Nada é enviado para a internet.
Senhas usam hash PBKDF2 com *salt*. O app guarda **uma cópia de segurança por dia** (as 7 últimas, em `backups/`);
também há backup manual em *Ajustes → Conta*. Versões anteriores usam a mesma pasta e continuam funcionando.

## Limites conhecidos

- Importação de até 100 mil linhas por arquivo; o XLSX é lido a partir da primeira aba.
- A estimativa dos próximos pontos continua a tendência recente: é uma referência, não uma previsão garantida.
- Números como `1.234` (sem vírgula) são lidos como decimal. Prefira planilhas com vírgula decimal ou ponto de milhar completo (`1.234,56`).
- Relação entre colunas não prova que uma causa a outra.

## Estrutura do repositório

```
monitor_estatistico.py   aplicação completa (arquivo único)
assets/                  logo, ícone e banner
LICENSE                  MIT
```

## Licença

[MIT](LICENSE)
