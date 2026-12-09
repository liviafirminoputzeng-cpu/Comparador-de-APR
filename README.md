# Comparador de APR, HAZOP IV/V e matriz APR

O site tem quatro funções independentes no topo:

- **Comparador de APR:** comparação de duas revisões, candidatos a BowTie e geração dos BowTies existentes.
- **HAZOP IV/V:** recebe um PDF HAZOP, seleciona cenários com severidade IV ou V em S, P, M ou I e entrega uma planilha `.xlsx`.
- **Matriz APR IV/V:** recebe somente a APR atualizada, seleciona cenários IV/V e preenche o bloco APR do modelo `assets/modelo_matriz_apr_hazop.xlsx`. O bloco HAZOP e o número do BowTie ficam vazios para preenchimento posterior.
- **BowTies APR + HAZOP:** recebe a APR e o HAZOP atuais em PDF e a lista de elementos dos P&IDs em XLSX, produz a matriz de correlação e um rascunho de BowTie por cenário APR IV/V ou HAZOP IV/V não correlacionado, em XLSM e PDF. O pacote ZIP traz todos os arquivos; os BowTies também podem ser baixados um por vez.

### Salvar e retomar o progresso de BowTies

Na área **BowTies APR + HAZOP**, use **Salvar progresso (.zip)** após definir as correlações e depois de gerar os resultados. Esse arquivo inclui a APR, o HAZOP, a lista XLSX quando enviada, as correlações escolhidas, a identificação do projeto e o último pacote de resultados válido. Se você modificar os vínculos ou a lista depois da geração, o resultado anterior não será salvo como se ainda correspondesse às novas escolhas: gere novamente e então baixe outro arquivo de progresso.

Para continuar depois, abra a mesma área, selecione o ZIP em **Retomar análise** e clique em **Retomar análise do arquivo**. A página recupera os arquivos, as correlações e os resultados salvos. A sessão do Streamlit continua temporária: guarde o ZIP em local controlado e baixe uma nova cópia após cada alteração que deseja conservar. O arquivo inclui os relatórios integrais; não o compartilhe fora da equipe autorizada. Limite do arquivo de progresso: 200 MB compactados e 450 MB de dados internos.

## Criar BowTies a partir dos dois estudos

1. Selecione **BowTies APR + HAZOP** e envie a APR e o HAZOP atuais. Confira a tabela com os cenários IV/V e seus IDs. O filtro considera S, P, M ou I.
2. Expanda cada cenário HAZOP e indique o(s) evento(s) topo da APR que têm ligação demonstrável com sua consequência. Um HAZOP pode ter mais de um vínculo. Se houver dúvida, deixe sem vínculo. A matriz separa os não correlacionados para revisão.
3. Baixe o **modelo vazio da lista de elementos**. Preencha uma linha por elemento com `CENARIO_APR`, `CENARIO_HAZOP`, `BARREIRA`, `SITE CODE`, `ID`, `TAG`, `DESCRIPTION`, `FLOC` e, quando disponíveis, `TC_LIST` e `AMEACA_OU_CONSEQUENCIA`. Pelo menos um dos dois IDs de cenário deve ser preenchido. A barreira deve ser indicada explicitamente como B1 a B10. O site não deduz a barreira apenas da TAG. Os elementos sem campo obrigatório ou com ID de cenário inexistente ficam em pendências.
4. Envie a lista preenchida e clique em **Gerar matriz e BowTies em Excel e PDF**. Baixe o ZIP com todos, ou escolha um BowTie e baixe seu XLSM ou PDF separadamente.

Os novos XLSM partem de `assets/modelo_bowtie_integrado.xlsm`, uma cópia sem os textos, elementos, dados SAP e links externos do exemplo fornecido. Conserva as abas **BT**, **B1–B10**, **SAP**, **Def**, **DATA** e **BT - Todos**, bem como sua formatação estrutural e o projeto VBA. A aba BT recebe o evento topo da APR, as causas da APR e do HAZOP como possíveis ameaças, e os efeitos da APR como possíveis consequências. Cada aba B1–B10 recebe somente as linhas destinadas a ela na lista enviada; SITE CODE e ID vinculam-se a `BT!$V$5` e `BT!$W$5`. As demais abas mantêm estrutura e ficam sem dados do exemplo; DEF/DATA não são automaticamente homologadas. O PDF é uma representação legível do diagrama e das barreiras, não uma impressão pixel a pixel das 15 abas do Excel.

Um HAZOP IV/V sem ligação APR gera rascunho com evento topo e consequências APR vazios, identificado como **pendente de validação**. A classificação, a independência, o encadeamento e a efetividade das barreiras precisam de conferência técnica à luz do **Anexo B – Guia Bow Tie rev. 7** e do **Anexo 1D – Instrução Técnica para Validação de Bow Ties rev. 4**. O site não usa os textos da planilha de exemplo para preencher projetos novos.

As áreas de acompanhamento e planilha de carga não integram esta versão.

## APR sem número de nó

O extrator reconhece cabeçalhos como `Nó 01 - Sistema de Gás`, `Sistema: Sistema de Gás`, `Título do cenário: Sistema de Gás`, `Planilha 03 - Sistema de Gás` e um título imediatamente antes de `Situação do Estudo:`. Quando o PDF não informa número de nó, a coluna **Nó** fica vazia; o título extraído entra em **Sistema** e um ID técnico começando por `SEM-NÓ-` evita colisões. Esse ID identifica a linha no processamento e **não é um número de nó informado pela APR**. Se nem o título for reconhecido, o trecho de análise é usado como apoio, quando existir. Na comparação, correspondências com nó ausente são marcadas **REVISAR**. Confira os títulos e os pares antes de utilizar os resultados.

## Nós fora de ordem ou sem numeração no HAZOP

O filtro HAZOP lê o número e o título de cada seção, inclusive números como `1.9`, `1.10` e `8.5`, sem presumir que os nós estejam em ordem no PDF. O Excel de cenários IV/V é ordenado numericamente por nó e depois por cenário. Se uma seção tiver somente um título, a coluna **Nó** permanece vazia, o título é preservado em **Sistema** e a linha recebe um ID técnico `SEM-NÓ-` para evitar colisões. Essas seções aparecem depois dos nós numerados. Confira o título e os dados extraídos antes de usar a planilha.

## O que o site entrega

- Um Excel com a comparação entre as duas versões da APR e os candidatos a BowTie.
- Um Excel independente com os cenários IV/V do HAZOP enviado.
- Um Excel independente com a matriz APR preenchida com os cenários IV/V da APR atualizada.
- Um BowTie novo por cenário da APR atualizada, em `.xlsx`, no desenho do arquivo `NÓ_1.xlsx`. Você pode baixar um arquivo ou todos em ZIP.
- A atualização individual de um BowTie `.xlsm` existente, mantendo o desenho e os macros desse arquivo enviado. Para isso, selecione o cenário correspondente e envie o `.xlsm` no campo opcional.

Na aba **BT**, entram apenas o evento topo, as ameaças e as consequências. As colunas B1 a B10 mantêm suas cores e ficam livres de textos das salvaguardas. Cada salvaguarda identificada na APR vai para a aba de barreiras correspondente; os modos de detecção não entram nos BowTies. Nos itens **SM2, SM7, SM8 e SM10**, o código vai para a coluna **TAG** e o restante do texto vai para a descrição. Os demais campos de TAG só são preenchidos se houver evidência na APR. Todo o texto visível nas planilhas geradas é convertido para letras maiúsculas. As tabelas terminam na última linha preenchida, respeitando as linhas de cabeçalho e as mesclagens necessárias. As cores, cabeçalhos, larguras e estilos vêm do modelo original; novas ameaças e consequências repetem a formatação das anteriores. Nos BowTies novos, classificações que precisam de confirmação vão para a aba **A_conferir**. Informações de SAP, FLOC e outras fontes não enviadas com a APR não são preenchidas.

Nas abas de barreiras, a coluna **ID** de cada linha preenchida usa `=BT!$W$5`. O mesmo vale para a coluna ID da aba **BT - Todos** quando ela existe. Em um arquivo novo, `BT!W5` recebe o identificador do cenário extraído da APR; ao atualizar um `.xlsm`, um ID já registrado em `BT!W5` é mantido. Quando texto e código correspondem, aplicam-se as associações fornecidas pela equipe: SP19/procedimento de execução, SP13/SPDA e SP45/drenagem da área de descarregamento em B1; procedimento operacional de emergência em B8; SM1/brigada em B9; SM4/dique, SM10/kit de proteção ambiental e SM8/Diphoterine em B6. A classificação dessas associações é uma regra da equipe e continua sujeita a conferência técnica.

O novo arquivo `.xlsx` não tem macros porque o modelo `NÓ_1.xlsx` também não tem. Os macros de um `.xlsm` que você enviar para atualização são mantidos. A atualização preserva outros dados já existentes no BowTie enviado para sua conferência; esses dados anteriores não são confirmados pela APR. Confira as classes das barreiras e o conteúdo dos arquivos antes de usá-los.

## Usar no site

Selecione a função desejada no topo. Para **HAZOP IV/V**, envie somente o relatório HAZOP e baixe o Excel. Para **Matriz APR IV/V**, envie somente a APR atualizada e baixe a matriz. Na matriz, o campo de número de Evento Topo/BT não é inferido pela severidade.

Para continuar usando o comparador:

1. Envie os PDFs da APR antiga e da APR atualizada, nessa ordem.
2. Clique em **Extrair cenários das duas APRs** e depois em **Comparar os cenários**.
3. Na aba **Planilha de comparação**, confira os resultados e clique em **Gerar e baixar comparação em Excel (.xlsx)**. O download começa com um clique.
4. Na aba **BowTies por cenário**, selecione um cenário e clique em **Gerar e baixar este BowTie (Excel)**.
5. Se você já tem um BowTie `.xlsm` desse cenário, envie esse arquivo no campo opcional antes de baixar a atualização: a versão atualizada será `.xlsm` e manterá as macros.
6. Clique em **Gerar e baixar todos os BowTies (.zip)** para baixar um `.xlsx` novo por cenário disponível. Para incluir cenários que não são candidatos, marque a opção antes do download. O ZIP é preparado na tela após a comparação, então arquivos grandes podem exigir alguns instantes antes de o botão aparecer.

## Rodar no VS Code, Windows

Abra esta pasta no VS Code. No terminal PowerShell, execute:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run app.py
```

Se `.venv` já existe, execute apenas os dois últimos comandos. Se o site já está rodando, interrompa-o no terminal com `Ctrl+C` antes de iniciá-lo novamente.

## Integrar ao site publicado

**Confira primeiro a versão no GitHub.** Este pacote foi preparado com base no ZIP de 12/11/2026 disponível no projeto. Se o repositório atual recebeu mudanças depois desse ZIP, integre as alterações aos arquivos atuais antes de publicar; substituir `app.py` pela cópia do pacote pode apagar funcionalidades mais recentes. A área de planilha de carga não existia nesse ZIP; sua remoção no site publicado depende da integração com o código atual.

Os arquivos de HAZOP são `hazop.py`, `analise_export.py` e `assets/modelo_matriz_apr_hazop.xlsx`. A leitura de APR sem nó exigiu ajustes em `app.py`, `extracao.py`, `comparacao.py`, `exportacao.py`, `bowtie_excel.py` e `bowtie_modelo_no1.py`. Na integração, remova o menu e os arquivos das antigas áreas de acompanhamento e planilha de carga, preservando o comparador e os BowTies atuais. Não envie `.venv`, PDFs de clientes ou arquivos Excel de teste ao repositório.
