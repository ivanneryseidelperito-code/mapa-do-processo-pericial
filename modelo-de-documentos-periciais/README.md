# modelo-de-documentos-periciais

Skill "Modelos de Documentos Periciais" (método CLARA — diligências): pedido de documentos ao Juízo e termo de diligência às partes, no layout tipográfico do perito Ivan Nery Seidel.

- `SKILL.md` – instruções da skill
- `scripts/gerar_documento.py` – gera o .docx a partir de `dados.json` (`tipo`: `pedido` ou `termo`)
- `modelo/Modelo_de_pedido_de_documentos.docx` – modelo em branco de pedido; base tipográfica do script
- `modelo/Modelo_de_Termo_de_Diligencia.docx` – modelo em branco de termo de diligência, no mesmo layout

Os modelos não contêm dados de processos: cada espaço traz um campo entre colchetes indicando o conteúdo exigido (ex.: "[Nº do processo – padrão CNJ]", "[Documento 1 – espécie, nº, período de referência e quesito vinculado]"). Exemplos de entrada usam dados fictícios.
- `exemplos/pedido.json`, `exemplos/termo.json` – exemplos de entrada
- `APRENDIZADO.md` – histórico das regras (fora da SKILL.md para economizar tokens)

```
python3 modelo-de-documentos-periciais/scripts/gerar_documento.py dados.json Saida.docx [--modelo base.docx]
```

Requisito: `lxml`.

## Layout da base

A4; margens sup. 3 cm, esq. 3 cm, inf. 2 cm, dir. 2 cm; cabeçalho com logotipo "Ivan Seidel — Perito Contábil e Financeiro"; rodapé verde com contatos. Endereçamento em quadro (Dupincel Versalete Text); quadro de identificação dos autos em negrito itálico — Processo, Ação (classe), Juízo (só no termo) e partes, estas com menu suspenso de qualificação (Autor/Autora, Exequente, Requerente, Reclamante, Embargante, Impetrante, Promovente; Réu/Ré, Executado/a, Requerido/a, Reclamado/a, Embargado/a, Impetrado/a, Promovido/a); corpo em Dupincel Text 12 pt, justificado, com recuo de primeira linha por tabulação; alíneas a), b)… automáticas (reiniciadas por grupo); fecho recuado; local/data; assinatura centralizada (nome e CRC/RS).

## Estrutura gerada

- **Termo de diligência** (NBC TP 01 (R2), item 23, a-g): destinatários → Processo, Ação, Juízo e partes (menu de qualificação) → título e nº → qualificação (CPC 156; CRC, CNPC se houver, e-mail e telefone) → solicitação vinculada ao objeto (CPC 473 §3º; NBC TP 01 (R2) e NBC PP 01 (R2); reunião técnica opcional) → documentos por diligenciado, com período e quesito → prazo, local e forma, com pedido de aviso de envio → complementação e contato → comunicação ao Juízo em caso de recusa (itens 22 e 30) → ciência e acesso dos assistentes (CPC 466 §2º; item 25) → "Atenciosamente," → local/data → assinatura (CNPC se houver).
- **Pedido de documentos**: Juízo → Processo, Ação e partes (menu de qualificação) → qualificação → relato do termo não atendido (itens 22 e 30), se houver → requerimento: intimação da parte (CPC 396), citação de terceiro (CPC 380 II e 401) ou requisição a repartição pública (CPC 438), sempre com CPC 473 §3º → documentos → prorrogação do prazo do laudo (CPC 476), opcional → "Nestes Termos, / Pede e aguarda deferimento." → local/data → assinatura.
