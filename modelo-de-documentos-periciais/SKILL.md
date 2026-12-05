---
name: modelo-de-documentos-periciais
description: Gera termo de diligência (NBC TP 01 (R2), itens 19-30) ou pedido de documentos ao Juízo (CPC 396, 401, 438, 473 §3º, 476) em Word, no layout do perito. Usar quando pedirem documentos faltantes para a perícia.
---

# Modelos de Documentos Periciais (método CLARA — diligências)

Ativação: "pede documentos", "pedido de documentos", "termo de diligência", "intimar a parte a juntar", ou etapa E2 da proposta de honorários (documentos faltantes).
Saída: `<tipo>_<nº processo>.docx` + resumo no chat (máx. 6 linhas).

## 0. Economia de tokens (obrigatória)
- Fonte = Mapa do Processo, autos já lidos ou dados informados. Não reler autos; PDF só para lacuna pontual.
- Não redigir nem ler o modelo/script: preencher JSON e executar. Correção = alterar JSON e regerar.
- Não transcrever o documento no chat; não explicar normas.
- Perguntas: 1 rodada, só se faltar a lista de documentos. Demais lacunas → `[A CONFIRMAR]` (o script lista).

## 1. Modelo (obrigatório — não alterar)
```
git clone --depth 1 https://github.com/ivanneryseidelperito-code/mapa-do-processo-pericial /tmp/mpp
python3 /tmp/mpp/modelo-de-documentos-periciais/scripts/gerar_documento.py dados.json <saida>.docx
```
- Base única: `modelo/Modelo_de_pedido_de_documentos.docx` (cabeçalho, rodapé, margens, Dupincel, quadros, alíneas e assinatura). `modelo/Modelo_de_Termo_de_Diligencia.docx` é o termo em branco no mesmo layout. Os modelos contêm só campos entre colchetes (ex.: "[Nº do processo – padrão CNJ]"), sem dados de outros autos; manter assim em qualquer atualização.
- O script lista como pendência todo campo "[...]" remanescente; documento com pendência não vai para protocolo.
- Proibido recriar o documento (python-docx/docx-js) ou trocar fontes, margens, cabeçalho, rodapé e ordem. Repositório inacessível → `--modelo <arquivo anexado>`.
- Textos fixos, fundamentos e fecho estão no script; novo texto padrão → alterar o script e registrar em `APRENDIZADO.md`.

## 2. Contexto — escolha do tipo
| Situação | `tipo` | Fundamento |
|---|---|---|
| Solicitação às partes ou a terceiros (regra; após nomeação ou reunião técnica) | `termo` | CPC 473 §3º e 466 §2º; NBC TP 01 (R2) itens 19-25, 29 |
| Termo não atendido (recusa, omissão, entrega parcial) | `pedido` + `termo_anterior` | NBC TP 01 (R2) itens 22 e 30; CPC 396 |
| Documento em poder de terceiro | `pedido`, `destinatario_tipo: terceiro` | CPC 380 II, 401 |
| Documento de repartição pública | `pedido`, `destinatario_tipo: reparticao` | CPC 438 |
Imparcialidade (CPC 466; NBC PP 01 (R2)): o perito relata o fato e requer a exibição; não pede sanção nem presunção contra a parte (CPC 400 é matéria do Juízo).

## 3. Análise — dados.json
Comuns: `tipo`, `processo`, `acao` (classe da ação, linha "Ação:" abaixo do processo), `juizo` ("nª Vara Cível da Comarca de [cidade]"), `partes` [`{rotulo, nome}`, rótulo da capa com dois-pontos e gênero dos autos; partes 1 e 2 saem no menu suspenso de qualificação do modelo], `cidade`, `data` (dd/mm/aaaa; omitida = hoje), `cnpc` (só se informado; entra na qualificação e na assinatura), `paragrafos_extras`.
- `termo` (item 23 da NBC TP 01 (R2), alíneas a-g): `numero` (opcional), `destinatarios` (padrão "À/Ao <rótulo> – <nome>"; terceiro: informar), `grupos` [`{titulo, documentos}`], `prazo_data` + `prazo_hora` (preferível) ou `prazo_dias`, `forma`/`local` (padrão: e-mail do perito ou juntada aos autos), `reuniao_tecnica`, `ciencia_assistentes` (padrão true).
- `pedido`: `destinatario_tipo` (`parte` | `terceiro` | `reparticao`), `parte_intimada` com artigo ("o Executado"), `terceiro` (nome), `reparticao` com preposição ("ao INSS"), `documentos`, `prazo_dias` (omitido = "no prazo que V. Exa. fixar"), `termo_anterior` {`data`, `referencia` ("Evento 45, OUT2" / "Id. 123"), `prazo_final`, `parcial`}, `prorrogacao` (true → CPC 476).
Item de documento: texto ou `{documento, periodo, quesito}` → "Contrato nº 123, completo (quesito 2 do Autor)"; "Extratos da conta nº X do período de 01/2020 a 12/2024". Um documento por item, identificação objetiva, só o vinculado ao objeto e aos quesitos (itens 20 e 28); sem justificativa ou opinião. O script pontua e numera a), b)… por grupo.
Exemplos: `exemplos/pedido.json`, `exemplos/termo.json`.

## 4. Revisão
- O script lista pendências; não refazer verificações que ele faz.
- `soffice --headless --convert-to pdf` e inspecionar a página 1 (quadros, alíneas, local/data, assinatura).
- Conferir nº do processo, juízo, rótulos, parte intimada e referência do termo anterior com o Mapa/autos.
- Termo enviado: guardar comprovante de envio/recebimento (relato no laudo — NBC TP 01 (R2), item 58, e).

## 5. Entrega
SendUserFile com o .docx. No chat: tipo, destinatário, nº de itens por parte, prazo e pendências `[A CONFIRMAR]`.

## 6. Autoaprendizado
Crítica ou correção do perito: (1) corrigir JSON e regerar; (2) converter em regra curta e geral, indicando a seção; (3) `propose_skills` (kind: improvement, target: modelo-de-documentos-periciais); causa no script → corrigir e testar; (4) registrar em `APRENDIZADO.md`, sem dados das partes; (5) sincronizar com o GitHub se o perito pedir. Não vira regra: dado do caso ou instrução pontual.
