Automacao Valor Cheio - Rede Decisao

ESTRUTURA DO PROJETO
Automacao_Valor_Cheio/
|-- automacao_valor_cheio.py
|-- config.xlsx
|-- README.txt
|-- entrada/
|-- saida/
`-- logs/

FASE 1 - Terminal:
python automacao_valor_cheio.py --escalonamento "entrada/TestePython.xlsx" --mensalidades "entrada/Fonte.xlsx" --aba-mensalidades "7x - 2705 - 2026"

FASE 2 - Operacao:
python automacao_valor_cheio.py --interface

Para gerar .exe depois de validar:
pip install pyinstaller openpyxl
pyinstaller --onefile --windowed automacao_valor_cheio.py

Regra de seguranca:
Se tiver certeza, preenche. Se tiver duvida, nao preenche e registra no log.

Classificacao pela Chave/Sala:
Infantil: 0 a 1 ano, G1, G2, G3, G4, G5
Fund I: F1 a F5
Fund II: F6 a F9
Medio: M1 a M3

Regra de busca atualizada:
1. A fonte e indexada por Unidade + Codent + Etapa + Serie.
2. Se a linha da Pagina1 for de uma serie especifica, usa somente aquela serie.
3. Se a linha da Pagina1 for de um grupo de series, usa a mensalidade que mais se repete no grupo.
4. Se houver empate, mensalidade zerada, serie sem fonte ou contexto incompleto, nao preenche e explica no log.

Saidas:
- A planilha processada vai para a pasta saida.
- O log de processamento vai para a pasta logs.
