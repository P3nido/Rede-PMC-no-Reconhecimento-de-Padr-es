# Rede PMC no Reconhecimento de Padrões

Rede neural **Perceptron Multicamadas (PMC / MLP)** implementada em Python com NumPy, sem frameworks de aprendizado de máquina. Ela classifica amostras de um produto em um de três tipos de conservante (A, B ou C), com base em 4 atributos medidos.

Trabalho prático da disciplina de **Redes Neurais** (Engenharia da Computação, UEMG).

## O que o projeto faz

- Treina uma rede com **4 entradas, 15 neurônios na camada oculta e 3 saídas** (uma por classe), com 130 amostras de treinamento.
- Valida em 18 amostras que a rede não viu.
- Faz validação cruzada com 5 redes (80% treino, 20% teste).
- Gera curvas de erro (EQM), matrizes de confusão e as planilhas de métricas do trabalho.

| Entrada | Atributo |
|---|---|
| x1 | Teor de água |
| x2 | Grau de acidez |
| x3 | Temperatura |
| x4 | Tensão superficial |

## Tecnologias

Python · NumPy · Matplotlib · openpyxl

## Como rodar

Requisito: Python 3.

```bash
git clone https://github.com/P3nido/Rede-PMC-no-Reconhecimento-de-Padr-es.git
cd Rede-PMC-no-Reconhecimento-de-Padr-es
python -m venv .venv
.venv\Scripts\activate        # Linux/macOS: source .venv/bin/activate
pip install -r requirements.txt
python main.py
```

Os gráficos são salvos em `graphics/` e as planilhas `Etapa5_metricas.xlsx` e `Tabela1_validacao.xlsx`, na raiz.

## Arquivos

| Arquivo | Conteúdo |
|---|---|
| `main.py` | Rede, treinamento, validação e geração dos resultados |
| `PP04_dados_*.txt` / `.xls` | Dados de treinamento e validação |
| `graphics/` | Gráficos gerados |
| `PP04_PMC-reconhecimento.pdf` | Enunciado do trabalho |
