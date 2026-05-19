# Sistema de Bolsistas UENF

Aplicativo desktop para auxiliar a seleção e classificação de bolsistas.

## Como Executar

```powershell
python main.py
```

Instale as dependências quando necessário:

```powershell
pip install -r requirements.txt
```

## Fluxo

1. **Pré classificação**
   - Carrega a planilha do Google Forms.
   - Preserva o arquivo original criando backup.
   - Trabalha em uma cópia.
   - Permite pesquisar, detectar duplicidades e excluir inscrições.
   - Gera uma planilha por `COORDENADOR e TÍTULO  DO PROJETO`.
   - Cada planilha sai com as abas `Discente` e `Universidade Aberta`.
   - Aceita variações nos nomes das colunas principais, como projeto escolhido, modalidade da bolsa, motivo e ranking final.
   - As colunas `motivo da desclassificação` e `classificação` ficam logo depois da primeira coluna que começa com `NOME`.

2. **Pós classificação**
   - Carrega a planilha retornada pelo professor.
   - Ordena a aba `Discente` pela coluna `classificação`.
   - Filtra `Universidade Aberta` sem `motivo da desclassificação`.
   - Gera a tabela de entrevistas nos horários informados.

## Arquivos Principais

- `main.py`: interface gráfica.
- `bolsista_processing.py`: regras de processamento das planilhas.
- `requirements.txt`: dependências do projeto.
