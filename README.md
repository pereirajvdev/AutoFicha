# AutoFicha

Automação do Gerador de Relatórios (RH e Folha) que exporta a **Ficha Financeira**
em PDF, um arquivo por matrícula/ano. Roda no Windows (pywinauto).

## Arquivos

| Arquivo | Função |
|---|---|
| `main.py` | Automação da interface, salvamento dos PDFs, `main()` |
| `entrada_fichas.py` | Parser/`--help`, **validação centralizada**, leitura da planilha e do `--registros` (sem dependência de Windows) |
| `retorno_fichas.py` | Registro dos PDFs salvos e JSON de retorno (`--retorno`) |
| `tests/` | Testes (`python -m pytest tests`) |

## Uso

```
python main.py PLANILHA.xlsx [--pasta PASTA]
python main.py AAAA-AAAA --mat NUMERO [--pasta PASTA]     # ou um único ano: AAAA
python main.py --registros JSON [--pasta PASTA] [--retorno ARQ.json]
python main.py --padrao                                    # outro plugin: matrícula 3198, ano 2026
```

Opções internas: `--retorno ARQUIVO.json`, `--perf`, `--debug`.

Exemplos:

```
python main.py vinculos.xlsx
python main.py vinculos.xlsx --pasta "D:\Fichas"
python main.py 2017-2024 --mat 22057
python main.py 2019 --mat 22057 --pasta "D:\Fichas"
python main.py --registros "[{\"matricula\":\"1234\",\"inicio\":2017,\"fim\":2019}]" --retorno ret.json
python main.py --padrao
```

Use **exatamente um** modo (planilha, anos+`--mat`, `--registros` ou `--padrao`).
Combinações inválidas são recusadas (código de saída 2) **antes** de abrir o sistema.

### Planilha `.xlsx`
- Colunas identificadas pelo **cabeçalho**, em qualquer posição/ordem (primeira aba;
  cabeçalho nas primeiras 20 linhas): matrícula (`Matrícula`, `Mat`), início
  (`Início`, `Inicio do vínculo`…) e fim (`Fim`, `Final`, `Término`…). Maiúsculas e acentos não importam.
- Datas como data do Excel, `DD/MM/AAAA` ou `AAAA-MM-DD`; matrícula inteira > 0.
- Linhas totalmente vazias (e linhas sem matrícula/início/fim) são ignoradas.
- Qualquer vínculo inválido (matrícula inválida, data ausente/inválida, início posterior ao fim,
  ano fora de 1900–2100) **impede todo o processamento**; a mensagem lista cada linha e o motivo.
- Cada vínculo define os anos `ano(início)`…`ano(fim)`.

### `--registros`
Lista JSON `[{"matricula":"1234","inicio":2017,"fim":2019}]` (anos). Todas as matrículas ficam
selecionadas juntas e cada ano da união dos vínculos é gerado uma vez (lógica original).

### `--pasta`
Pasta-base dos PDFs: `<PASTA>/<nome do servidor>/FICHA FINANCEIRA <ano>.pdf`. É criada se não
existir. Sem `--pasta`, usa o diretório padrão (`DIRETORIO_PADRAO` em `main.py`). O nome do servidor
vem da lista de funcionários exibida pelo sistema.

### `--padrao`
Inalterado: matrícula 3198, ano 2026. Aceita opcionalmente `--pasta`/`--retorno`; não pode ser
combinado com planilha, anos, `--mat` ou `--registros`.

## Integridade dos PDFs
Um ano só conta como concluído com o PDF **existente e com tamanho > 0**. Falha em um ano ou
matrícula é registrada e o processamento segue. Cada ficha é tentada até `MAX_TENTATIVAS_FICHA` (3) vezes.

## Retorno ao painel (`--retorno ARQ.json`)
Gravado sempre (mesmo com erro ou entrada inválida), de forma atômica:

```json
{
  "status": "sucesso | parcial | falha",
  "sucesso": true,
  "pastas_processadas": ["C:/Servidores/NOME DO SERVIDOR"],
  "total_pastas": 1,
  "total_fichas_salvas": 3,
  "falhas": [{"pasta": "C:/Servidores/NOME DO SERVIDOR", "ano": 2019, "motivo": "falhou"}],
  "erro": ""
}
```

- `sucesso`: todas as fichas salvas, sem falhas. `parcial`: ao menos um PDF salvo, mas houve falha/erro.
  `falha`: nenhum PDF salvo (`pastas_processadas` vazio).
- `pastas_processadas` só contém pastas onde há PDF real (reconferido em disco ao gravar).
- `falhas[].pasta`/`ano` podem ser `null` (ex.: matrícula não preenchida).
- `erro`: erro geral (entrada inválida, interrupção). Só `status` é novo; os demais campos e o
  significado de `sucesso` são os do formato anterior.
- Código de saída: 0 só em `sucesso`; 1 em `parcial`/`falha`; 2 em entrada inválida.

## Mudanças em relação à versão anterior
- Removido `--servidores` (substituído por `--pasta`, agora efetivo). O painel não deve mais enviá-lo.
- Planilha agora exige cabeçalho (antes: colunas A, B, C fixas, ignorando linhas inválidas).
- Validação antes de abrir a interface (antes ocorria depois).

## Testes
```
python -m pytest tests -v
```
Os testes rodam fora do Windows com stubs de `pywinauto`/`ctypes.windll`: validam entrada, salvamento/
confirmação de PDF, retorno e fluxo; **não** exercitam a automação real da interface.
