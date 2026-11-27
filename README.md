# Lattes Stats

Programa em Python 3 para processar arquivos XML de currículos da
Plataforma Lattes e gerar planilhas e gráficos com estatísticas sobre
formação, atuação profissional e produção acadêmica.

## Funcionalidades

O programa percorre uma pasta selecionada pelo usuário e extrai
informações dos arquivos XML de currículos Lattes, incluindo:

-   Nome, país de nascimento e data de atualização do currículo;
-   Identificador Lattes;
-   Instituição, vínculo e localização da atuação profissional;
-   Formação acadêmica: doutorado, mestrado, especialização e graduação;
-   Grande área, área, subárea e especialidade de atuação;
-   Contagens de trabalhos em eventos, artigos, livros e capítulos,
    projetos, patentes, processos ou técnicas, trabalhos técnicos e
    orientações.

A partir dos dados extraídos, o programa também produz recortes e
análises específicas:

-   Currículos de pessoas nascidas na Itália e com atuação profissional
    no Brasil;
-   Currículos de pessoas nascidas no Brasil com referências a
    instituições ou organizações italianas nos campos de formação;
-   Distribuição dos currículos por país de nascimento;
-   Distribuição dos italianos por estado brasileiro;
-   Formação acadêmica e produção bibliográfica, técnica e de orientação
    dos italianos;
-   Distribuição dos italianos por grande área, área, subárea e
    especialidade de atuação.

## Arquivos gerados

Ao executar o programa, são abertas janelas para selecionar:

1.  A pasta que contém os arquivos XML dos currículos;
2.  O caminho e o nome do arquivo Excel de saída (`.xlsx`).

O programa gera:

-   **Arquivo Excel (`.xlsx`)**: contém os dados extraídos e as tabelas
    de análise. Entre as planilhas estão `Dados`, `Italianos_no_Brasil`,
    `Brasileiros_na_Italia` e `Análises`. Os gráficos do Excel são
    organizados em planilhas de gráfico.
-   **Arquivo PDF (`.pdf`)**: reúne os gráficos estatísticos gerados.
-   **Imagens PNG**: arquivos individuais dos gráficos, salvos no mesmo
    diretório do arquivo Excel.

Os arquivos PDF e PNG são criados no diretório escolhido para o arquivo
Excel.

## Requisitos

-   Python 3;
-   Bibliotecas Python:
    -   `openpyxl`
    -   `PyQt5`
    -   `matplotlib`
    -   `Pillow`

Os módulos `xml.dom.minidom`, `os`, `time`, `sys`, `re` e `collections`
fazem parte da biblioteca padrão do Python e não precisam ser instalados
separadamente.

## Instalação das dependências

Escolha **uma** das opções abaixo.

### Opção 1 --- Instalação com pip

Recomenda-se criar um ambiente virtual para manter as dependências
isoladas.

``` bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install openpyxl PyQt5 matplotlib Pillow
```

Se o comando `python3 -m venv` não estiver disponível em uma instalação
Debian/Ubuntu mínima, instale primeiro o suporte a ambientes virtuais:

``` bash
sudo apt-get update
sudo apt-get install -y python3-venv
```

### Opção 2 --- Instalação com apt-get

Em distribuições baseadas em Debian ou Ubuntu, as dependências podem ser
instaladas pelos pacotes do sistema:

``` bash
sudo apt-get update
sudo apt-get install -y python3 python3-pyqt5 python3-openpyxl python3-matplotlib python3-pil
```

Essa opção instala as bibliotecas empacotadas pela distribuição. Os
nomes dos pacotes podem variar em outras distribuições Linux.

## Como executar

1.  Salve o arquivo `Lattes_Stats.py` em um diretório de sua
    preferência.
2.  Instale as dependências usando uma das opções acima.
3.  Abra um terminal no diretório em que está o programa.
4.  Execute:

``` bash
python3 Lattes_Stats.py
```

5.  Na primeira janela, selecione a pasta que contém os arquivos XML.
6.  Na segunda janela, escolha o nome e o local do arquivo Excel de
    saída.
7.  Aguarde o processamento. O programa exibe no terminal mensagens de
    progresso a cada 100 arquivos XML processados.

É necessário executar o programa em um ambiente com interface gráfica
disponível, pois a seleção das pastas e dos arquivos é feita por janelas
do PyQt5.

## Organização esperada dos dados de entrada

O programa espera receber arquivos XML de currículos Lattes exportados
no formato compatível com as tags e os atributos consultados no código.

-   Coloque os arquivos XML diretamente na pasta selecionada;
-   O processamento considera os arquivos cujo nome termina em `.xml`;
-   A pasta é percorrida sem busca recursiva em subdiretórios;
-   Os arquivos devem conter a estrutura de XML de currículo Lattes
    esperada pelo programa.

## Observações importantes

-   As análises são construídas a partir dos campos e das tags definidos
    no próprio código. Alterações no formato de exportação dos
    currículos podem exigir ajustes na extração.
-   As classificações de formação na Itália utilizam uma lista de termos
    pesquisados nos campos de formação dos currículos brasileiros.
-   A identificação de pessoas nascidas na Itália e atuantes no Brasil
    utiliza os campos de país de nascimento e país de atuação
    profissional.
-   O programa não consulta diretamente a Plataforma Lattes nem atualiza
    currículos; ele processa os arquivos XML fornecidos pelo usuário.
-   O programa pressupõe que os campos utilizados nas análises estejam
    presentes e em posições compatíveis com a estrutura de dados
    definida no código.

## Solução de problemas

**A janela de seleção não abre**

Verifique se o ambiente possui interface gráfica e se o PyQt5 está
instalado corretamente. A execução em servidores sem ambiente gráfico
pode exigir uma sessão gráfica ou uma configuração específica de
encaminhamento de interface.

**Erro `ModuleNotFoundError`**

Instale a biblioteca indicada na mensagem de erro. Se estiver usando um
ambiente virtual, confirme que ele está ativado antes de executar o
programa.

**Nenhum currículo foi processado**

Confira se a pasta selecionada contém arquivos `.xml` diretamente nela e
se os arquivos seguem o formato esperado.

**Falha ao salvar os resultados**

Verifique se o diretório de saída existe e se você tem permissão de
escrita nele. Escolha um nome de arquivo com extensão `.xlsx`.

<!--## Licença

A licença e as condições de redistribuição devem ser definidas pelos
responsáveis pelo programa.
-->
