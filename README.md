# JMSFicha

Gera as fichas financeiras (2008 e anteriores) automatizando o sistema legado **Folha**:
para cada combinação matrícula/ano preenche o Folha, salva o PDF temporário, lê o nome do
servidor e o ano no próprio PDF e move o arquivo para o destino final.

## Entradas (use apenas UMA por execução)

| Forma | Exemplo |
|---|---|
| Planilha | `python main.py planilha.xlsx` |
| `--mat` | `python main.py --mat 1234 2001-2005` |
| `--registros` | `python main.py --registros "[{\"matricula\":\"1234\",\"inicio\":2007,\"fim\":2008}]"` |

- **Planilha:** coluna A = matrícula; coluna B = período `AAAA-AAAA`. O formato anterior
  (datas inicial e final nas colunas B e C) continua aceito. Linhas de matrículas repetidas são somadas.
- **Período `AAAA-AAAA`:** o inicial não pode ser maior que o final nem menor que 2001
  (regra que já existia no `--mat`; vale também para a planilha).
- **`--registros`:** lista JSON com `matricula`, `inicio` e `fim` (anos).
- Combinar duas formas de entrada encerra com erro (código 2).

Opções: `--pasta "CAMINHO"` (qualquer entrada), `--servidores "DIR"`, `--retorno arq.json`, `--perf`.

## Destino dos PDFs

| Modo | Pasta | Nome do arquivo |
|---|---|---|
| sem `--pasta` | `<Servidores>/<nome lido do PDF>/` | `FICHA FINANCEIRA <ano>.pdf` |
| com `--pasta` | a pasta informada (sem subpastas) | `FICHA FINANCEIRA <ano> - <nome lido do PDF>.pdf` |

Com `--pasta` o nome vai no arquivo porque uma única pasta recebe fichas de vários servidores
e, sem isso, o PDF de um sobrescreveria o de outro. `--servidores` é ignorado quando há `--pasta`.

## Retorno (`--retorno`)

Gravado sempre ao final (atômico), inclusive em falha parcial ou total. Exemplo:

```json
{
  "sucesso": false,
  "status": "sucesso_parcial",
  "pastas_processadas": [
    "C:\\Users\\Joao Castro\\Desktop\\JOAO\\Servidores\\ANA SOUZA",
    "C:\\Users\\Joao Castro\\Desktop\\JOAO\\Servidores\\BRUNO LIMA"
  ],
  "total_pastas": 2,
  "total_fichas_solicitadas": 4,
  "total_fichas_salvas": 3,
  "falhas": [
    {"mensagem": "Erro ao organizar o PDF (matrícula 1111, ano 2008).", "matricula": "1111", "ano": 2008}
  ],
  "erro": "1 de 4 ficha(s) não foram geradas (detalhes em 'falhas')."
}
```

- `pastas_processadas` = pastas que **de fato receberam** um PDF confirmado, sem duplicatas
  (registradas no momento em que o arquivo é salvo, nunca deduzidas).
- `status`: `sucesso_total`, `sucesso_parcial` ou `falha` (nenhum PDF = falha).
  `sucesso` é `true` somente em `sucesso_total`.
- Campos anteriores mantidos; novos: `status`, `total_fichas_solicitadas` e, em `falhas`, `matricula` e `ano`.
- Código de saída: `0` só em `sucesso_total`; `1` em parcial/falha; `2` argumentos inválidos.

## Falhas parciais

Falha em uma matrícula/ano é registrada e o processamento segue. Como o estado da tela do Folha
fica incerto após uma falha, o Folha é reiniciado (abrir, login, janela interna) antes da próxima
combinação. Se o reinício não for possível, as combinações restantes entram em `falhas`.

## Testes

```
python -m unittest discover -s tests -v
```
Rodam em qualquer sistema (bibliotecas do Windows/GUI são simuladas; o restante é o código real).
