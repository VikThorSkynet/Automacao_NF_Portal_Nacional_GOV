# Automacao_NF_Portal_Nacional_GOV

Para abrir a janela de acompanhamento no Windows, com Google Chrome instalado:

```powershell
python -m pip install -r requirements.txt
python "Novo programa de NF/interface.py"
```

Na central em CustomTkinter, escolha a planilha para conferir o intervalo.
No modelo com **CEP** no cabeçalho D1, o CPF continua em C, o CEP fica em D,
o valor em E, a chave em F e o erro em G. Descrição, alíquota, competência,
linha inicial e quantidade são lidas de H2, H4, H7, H10 e H13.
O modelo anterior usa valor em D, chave em E, erro em F e parâmetros em G.

## Como cada campo é preenchido

**Linhas emitidas.** Uma linha entra no lote quando tem CPF/CNPJ em C, CEP válido em D
(só a partir da competência 01/2027) e valor numérico em E, sem chave em F, sem Erro em G e com E fora do amarelo.
Um texto em G que começa com **Erro** bloqueia a linha. Um texto que começa com **Pulada**
é só anotação: a linha volta no próximo lote e, quando a nota sai, a anotação é apagada.
O motivo de cada linha ignorada aparece no log.

**Lote autônomo (pausa sem resposta).** Toda pausa tem prazo de 1 minuto. A central mostra
até que horas espera e o que vai fazer. Sem resposta, ela age sozinha:

| Pausa | O que a central faz sozinha |
|---|---|
| Problema da nota antes do clique em Emitir (tela, lista, campo) | anota em G `Pulada dd/mm hh:mm (sem resposta em 60 s): <motivo>`, descarta o rascunho e segue |
| Emissão sem confirmação da chave | escreve em G `Erro dd/mm hh:mm: a emissão ficou sem confirmação...`, libera a pendência e segue |
| Sem internet, planilha bloqueada, tela Nova NFS-e | tenta de novo a cada minuto |
| Sessão expirada | espera você entrar de novo, sem prazo |

Depois de 5 notas puladas seguidas, a central para de pular e espera você, porque o problema
provavelmente é geral (portal fora do ar, por exemplo). Ao voltar, abra a planilha, leia a coluna G,
corrija o que for preciso e rode o lote de novo. As linhas "Pulada" voltam sozinhas. Numa linha
"Erro", confira o motivo e apague a célula para emitir de novo.
No caso "emissão sem confirmação", procure a nota no portal: se ela saiu, ponha a chave em F.

**Endereço do tomador só com IBS/CBS Sim.** Até 31/12/2026 (IBS/CBS Não), a nota sai **sem o endereço
do tomador**: o programa não marca "Informar endereço" e não lê a coluna D. Assim, um CEP vazio ou errado
não impede a nota. O portal só exigia o endereço por causa do código indicador da operação, que existe
apenas com IBS/CBS Sim. Em 30/11/2026, a NFS-e da linha 24 foi gerada sem endereço.
A partir de 01/01/2027 (IBS/CBS Sim), o endereço volta a ser preenchido pelo CEP da coluna D, com as regras abaixo.
**Testar até o CEP** sempre usa o CEP.

**Por que alguns CEPs "travam".** A tela do portal consulta a própria base de CEPs. Para um CEP que não
está nessa base (ex.: 33230-080), a resposta vem vazia. Por causa de um erro no código do portal, o
"Por favor, aguarde..." nunca some. Um CEP que aparece no Google pode não existir na base dos Correios
(sites agregadores listam toda a faixa da cidade). Confira no ViaCEP ou no site dos Correios.

**CEP do tomador (coluna D).** A planilha pode ter qualquer grafia com 8 dígitos:
`33.230-049`, `33230-049`, `33230049`, número do Excel ou texto com prefixo (`MG 33230049`).
O programa tira tudo que não é número e digita só os 8 dígitos. A máscara do portal
mostra o CEP como `33.230-049`. A busca do CEP preenche município, bairro e rua.
O CEP geral de Lagoa Santa (`33.400-000`) trava a busca do portal em
"Por favor, aguarde..." e por isso a linha é ignorada com aviso. Use o CEP da rua.
Às vezes a busca trava até com um CEP de rua comum. Se ela passar de 20 s, o programa
**pula a linha sozinho**: descarta o rascunho, abre uma DPS nova (Pessoas) e segue para a próxima.

**Pular uma nota.** Em qualquer pausa antes do clique em **Emitir NFS-e**, o botão
**Pular esta nota** descarta o rascunho e segue para a próxima linha. Depois do clique em Emitir,
o botão fica desativado, para nunca perder a chave de uma nota emitida.
Toda linha pulada (por você, por CEP travado ou por pausa sem resposta) recebe em G a anotação
`Pulada dd/mm hh:mm (...)` com o motivo. Ela fica sem chave e volta no próximo lote.
No fim, o log lista as linhas puladas, e o progresso mostra quantas foram.

**Número do endereço do tomador.** O portal exige o Número. A planilha não tem esse dado,
então o programa digita `S/N` quando o portal deixa o campo vazio.

**IBS/CBS.** Para o Simples Nacional, informar IBS/CBS só é obrigatório a partir de
01/01/2027 (Ato Conjunto RFB/CGIBS nº 4/2026). O programa decide pela competência em H7
(ou G7 no modelo antigo):

| Competência | Preencher IBS/CBS | Pessoas | Valores |
|---|---|---|---|
| até 31/12/2026 | Não | pula Compras Governamentais e Destinatário, que ficam desativados | pula CST 000 e classificação 000001 |
| a partir de 01/01/2027 | Sim | Compras Governamentais Não; Destinatário Sim | CST 000 e classificação 000001 |

**Ordem da tela Pessoas (portal 1.8.0.0, 12/2026).** A data de competência vem primeiro. Depois dela
aparece a pergunta de IBS/CBS; a resposta libera **Prestador/Fornecedor**, que libera o resto da tela.
O programa espera cada liberação e ainda aceita a ordem antiga (pergunta antes da data).
Em Valores, a pergunta sobre ajuste da base de cálculo é opcional e fica em branco.
O caminho com IBS/CBS Sim nesta versão só foi testado em tela simulada: confira no portal antes
do primeiro lote com competência em 2027.

**Data de competência.** O portal só libera o emitente quando a data é digitada.
O programa clica no campo, apaga, digita a data tecla a tecla e sai com Tab.
Ele nunca cola o valor.

**CEP do emitente e CPF/CNPJ.** Também são digitados tecla a tecla. A máscara do portal entra um instante
depois de cada tecla; colando o valor, o portal às vezes responde "O CEP informado não é válido" e apaga o campo.
Se o CEP do emitente for recusado, o programa fecha o aviso e tenta até 3 vezes antes de pausar.

**Demais campos.** Pessoas: regime de apuração federal e municipal pelo Simples Nacional
e CEP do emitente 33230-190. Serviço: Lagoa Santa/MG, 08.02.01, NBS 122051300,
indicador 100301 e descrição de H2. Com IBS/CBS Não, o portal desativa o
**Código indicador da operação** (cinza e sem asterisco) e o programa deixa o campo em branco. Valores: valor de E, ISSQN sem suspensão,
retenção ou benefício, PIS/COFINS 00, retenção federal 0 e alíquota do Simples de H4.

**Ritmo.** O portal recarrega as listas (município, códigos) enquanto se digita. O programa
espera o "Por favor, aguarde..." sumir antes de Serviço e Valores, digita a busca devagar,
espera a lista assentar antes de clicar e, se o portal não registrar a escolha, tenta de novo
até 3 vezes no mesmo passo.

**Planilha aberta.** Com a planilha aberta no Excel, o Windows bloqueia a gravação
("Acesso negado", WinError 5). A nota já emitida não se perde: a chave fica guardada em
`.nfse-pendente.json`. O programa tenta salvar 5 vezes, com 2 s entre as tentativas,
porque o OneDrive pode segurar o arquivo por um instante. Se continuar bloqueado, ele pausa e pede
para fechar a planilha. Depois de fechar, clique em **Retomar** e a chave é gravada na coluna de chave.

## Botões da central

**Testar até o CEP** lê a primeira linha elegível com CEP, marca **Informar endereço**
no tomador e mantém o Chrome na tela **Pessoas** para conferência.
**Testar até revisão** prepara uma linha até a última tela sem enviar uma nota.
**Emitir lote** pede confirmação do arquivo e do intervalo. Ao abrir o Chrome,
entre com o certificado, abra **Emissão Completa** e clique em **Portal pronto**.

Para abrir a central com emissão bloqueada:

```powershell
python "Novo programa de NF/interface.py" --somente-teste
```

Use `--linha N` para restringir o teste ou uma emissão a uma linha do intervalo
configurado. Se escolher emitir, confira a revisão no Chrome e clique em
**Confirmar e emitir** na central.

Use `--teste-cep` para abrir a janela **Central NFS-e | Teste do CEP**.
Com `--planilha`, o teste abre o Chrome na tela de login. Após o login, abra
**Emissão Completa** nesse Chrome e clique em **Portal pronto** na janela do teste.

No Windows, o executável usa o Google Chrome instalado. Para recompilar, instale
o PyInstaller no ambiente virtual junto com as dependências do projeto e execute
`./compilar.ps1`. Por padrão, o executável fica em **Programa NFS-e**.

A chave de acesso confirmada é gravada como texto na coluna de chave. Ela tem 50 caracteres e,
desde 12/2026, pode ter letras maiúsculas. O programa lê a chave na tela de resultado; baixar o XML
passou a exigir uma validação humana, então essa alternativa depende do operador.
Uma rejeição definitiva do documento do tomador é gravada na coluna de erro como
`Erro dd/mm hh:mm: O portal rejeitou o documento do tomador...`.
Feche a planilha no Excel durante a gravação.
Em caso de pausa, use **Retomar** após resolver o motivo exibido. Se a tela tiver perdido
o rascunho, encerre e reabra o lote. O programa pula linhas que já têm chave.

Se uma emissão ficar incerta, consulte as notas emitidas no portal. Se encontrar
a nota, salve a chave na coluna correspondente antes de emitir novamente.
O arquivo `.nfse-pendente.json` guarda o estado da tentativa. **Testar até o CEP**
e **Testar até revisão** ficam disponíveis e executam em leitura.
A janela mostra a etapa, o progresso, os totais e o log da sessão.
