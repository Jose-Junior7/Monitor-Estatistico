<p align="center">
  <img src="assets/banner.svg" alt="Monitor Estatístico" width="100%">
</p>

<p align="center">
  <img alt="Python 3.8+" src="https://img.shields.io/badge/python-3.8%2B-0f6cbd?style=flat-square">
  <img alt="Sem dependências" src="https://img.shields.io/badge/depend%C3%AAncias-nenhuma-1b2838?style=flat-square">
  <img alt="Licença MIT" src="https://img.shields.io/badge/licen%C3%A7a-MIT-107c10?style=flat-square">
</p>

**Monitor Estatístico** acompanha os números da sua empresa e explica o que eles significam, **em português simples**.
Você cadastra indicadores ou importa uma planilha; o app mostra o que está bom, o que preocupa, estima o que vem pela frente e
gera o relatório pronto em **Excel, Power BI, Word ou HTML**. Para dúvidas, converse com o **Sigma**, o assistente embutido.

Não precisa entender de estatística: onde aparece um termo técnico há uma explicação ao passar o mouse, um botão **?** e uma aba de **Ajuda**.

---

## Começando

```bash
python monitor_estatistico.py
```

1. **Crie sua conta** (2 passos). Guarde o **código de recuperação** que aparece no final: ele só é mostrado uma vez.
2. **Traga seus dados** em *Planilhas*: CSV, Excel ou JSON (`Ctrl+I`), ou cole células copiadas do Excel.
3. **Leia o Painel**: a primeira linha diz se está tudo em ordem ou o que precisa de atenção.
4. **Pergunte ao Sigma** ou abra *Meu ano* para ver a retrospectiva do período.
5. **Gere o relatório** em *Relatórios*.

> Requisito: Python 3.8 ou superior com Tkinter (já vem no instalador oficial para Windows e macOS;
> no Linux, `sudo apt install python3-tk`). Não há `pip install`.

---

## Contas e privacidade

- As contas ficam num banco **SQLite** local (`~/.monitor_estatistico/dados.db`). Nada vai para a internet.
- Senhas são guardadas com **PBKDF2 + salt** (nunca em texto). O código de recuperação também é guardado só como hash.
- Depois de 5 senhas erradas a conta é bloqueada por 60 segundos.
- Esqueceu a senha? Use *Esqueci minha senha* com o código de recuperação (gera um código novo em seguida).
- A conta **só é apagada quando a pessoa pede**: *Ajustes → Conta → Excluir meu perfil* (pede a senha e a palavra EXCLUIR; dá para exportar os dados antes).
  A exclusão remove indicadores, medições, planilhas, alertas e conversas daquele perfil.
- Vários perfis podem usar o mesmo computador; os dados de cada um ficam separados.
- Uma **cópia de segurança automática por dia** (as 7 últimas) fica em `backups/`.

---

## O que ele faz

| Aba | Para que serve |
|---|---|
| **Painel** | Resumo em uma frase, números-chave, metas, alertas por gravidade e “o que os números dizem”. |
| **Indicadores** | Cartões com valor atual, variação, meta e selo de situação. Busca e filtro por categoria. |
| **Gráficos** | Evolução com faixa normal, pontos fora do normal e estimativa dos próximos dias, com um texto em português explicando. |
| **Previsões** | O que deve acontecer em 7 a 180 dias, com faixa de incerteza, nível de confiança, quando cada meta deve ser batida e risco de passar dos limites. |
| **Meu ano** | Retrospectiva em slides: nota do período (A a E), destaque, ponto de atenção, melhor/pior mês, previsões e plano de ação. |
| **Planilhas** | Importa CSV, TXT, JSON e XLSX (ou cola do Excel). Qualidade por coluna, agrupar e somar, tratar duplicadas/vazios/erros, relações entre colunas e transformar colunas em indicadores. |
| **Alertas** | Limites seus, valores fora do normal, tendências, sequências e dados parados. Sensibilidade ajustável. |
| **Relatórios** | Excel, Power BI, Word, HTML interativo, JSON e CSV. |
| **Sigma** | Assistente local (funciona sem internet): explica indicadores e termos, avalia, prevê, sugere ações e guia você pelo seu ano. |
| **Ajustes / Ajuda** | Empresa, conta, tema, preferências, backup, guia rápido e glossário. |

### Sigma, o assistente

Pergunte do seu jeito: *“como foi meu ano?”*, *“me guie pelo meu ano”*, *“o que devo fazer agora?”*,
*“previsão de vendas para 90 dias”*, *“o que é desvio padrão?”*, *“como importar uma planilha?”*.
Ele usa só os dados que estão no seu computador e guarda o histórico da conversa na sua conta.
É uma versão inicial baseada em regras: não é um modelo de linguagem e não inventa números — tudo que ele diz vem dos seus dados.

### Como a nota do período é calculada

Combina quatro coisas, cada uma de 0 a 100: **metas** (40%), **saúde dos alertas** (25%), **tendência** (20%) e **estabilidade** (15%).
Sem metas definidas, o peso é redistribuído. A letra vai de A (90+) a E (abaixo de 55).

### Como a previsão é feita

Ajuste de tendência linear sobre as últimas 120 medições, mais o efeito do dia da semana quando há dados diários suficientes.
A faixa de incerteza é de ~95%. É uma estimativa baseada no histórico: promoções, feriados e mudanças podem alterar o resultado.

---

## Relatórios

| Formato | Conteúdo |
|---|---|
| **Excel (.xlsx)** | *Resumo*, *Indicadores* (variação e % da meta são fórmulas), *Graficos* (gráficos nativos), *Medicoes* (pronto para tabela dinâmica), *Alertas* e uma aba por planilha importada. |
| **Power BI** | Pasta com modelo estrela em CSV (`fato_medicoes`, `fato_alertas`, `dim_indicadores`, `dim_calendario`, `insights` e dados importados), consultas Power Query, medidas DAX e atalho `.pbids`. |
| **Word (.docx)** | Resumo, o que os números dizem, retrospectiva do período com plano de ação, indicadores, alertas e planilhas. |
| **HTML interativo** | Painel navegável com abas, filtro por categoria, modo escuro e botão *Imprimir / PDF*. |
| **JSON / CSV** | Para integrar com outros sistemas ou abrir direto no Excel (`;` como separador, vírgula decimal). |

### Usando no Power BI

O `.pbix` só pode ser criado pelo próprio Power BI Desktop, então o app entrega o modelo pronto para carregar:
gere o pacote, abra `abrir_no_power_bi.pbids`, crie as relações do `LEIA-ME.txt` e cole as medidas de `medidas.dax`.

---

## Atalhos

| Tecla | Ação |
|---|---|
| `Ctrl+K` | Busca rápida: telas, indicadores e ações |
| `Ctrl+1` a `Ctrl+9` | Navegar entre as abas |
| `Ctrl+J` | Falar com o Sigma |
| `Ctrl+I` | Importar arquivo |
| `Ctrl+T` | Alternar tema claro/escuro |
| `Ctrl+,` / `F1` | Ajustes / Ajuda |
| `F5` | Atualizar a tela |
| `←` `→` | Passar os slides do *Meu ano* |

Clique no título de qualquer coluna de tabela para ordenar.

---

## Limites conhecidos

- Importação de até 100 mil linhas por arquivo; o XLSX é lido a partir da primeira aba.
- Números como `1.234` (sem vírgula) são lidos como decimal. Prefira vírgula decimal ou milhar completo (`1.234,56`).
- O código de recuperação é a única forma de recuperar uma senha esquecida: não há e-mail nem nuvem envolvidos.
- Erros inesperados são gravados em `~/.monitor_estatistico/erros.log` e o app continua funcionando.

## Estrutura do repositório

```
monitor_estatistico.py   aplicação completa (arquivo único)
assets/                  logo, ícone e banner
LICENSE                  MIT
```

## Licença

[MIT](LICENSE)
