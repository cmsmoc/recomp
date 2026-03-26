# 📋 Guia de Deploy — CMS Recomposição v2.0

## Arquivos do Sistema

```
Code.gs              → Backend Google Apps Script (v2)
index.html           → Dashboard principal
entidades.html       → Lista de entidades (com status manual + tooltip)
conselheiros.html    → Conselheiros (subtipo Gestor/Prestador + filtros)
inscricoes.html      → Inscrições e documentos
painel.html          → Painel admin (com health check, regras, status manual)
DEPLOY.md            → Este arquivo
```

---

## PASSO 1 — Atualizar o Google Apps Script

### 1.1 Colar o novo Code.gs
1. Abra a planilha Google Sheets
2. Menu: **Extensões → Apps Script**
3. Apague o código existente
4. Cole todo o conteúdo do novo `Code.gs`
5. Salve (Ctrl+S)

### 1.2 Executar setupConfig2 (NOVO — obrigatório na v2)
1. No editor GAS, selecione a função `setupConfig2`
2. Clique em **▶ Executar**
3. Autorize as permissões quando solicitado
4. Isso criará automaticamente as abas:
   - `config` — configurações gerais
   - `avaliacoes` — anotações da comissão
   - `regras_inconsistencias` — regras editáveis (NOVO)
   - `status_manual` — sobreescrita de status por entidade (NOVO)
   - `cadeiras` — mapeamento de IDs de cadeiras (NOVO)
   - Coluna `ID_CADEIRA` na aba `todosconselheiros` (NOVO)
   - Coluna `SUBTIPO` na aba `todosconselheiros` (NOVO)

### 1.3 Publicar nova versão
1. No GAS, clique em **Implantar → Gerenciar implantações**
2. Edite a implantação existente
3. Selecione **Nova versão** e salve
4. A URL permanece a mesma ✅

### 1.4 Testar a API
```
https://SUA_URL?action=healthCheck
```
Deve retornar `"ok": true` com a lista de checks.

---

## PASSO 2 — Preencher novas colunas na planilha

### Aba `todosconselheiros` — novas colunas

#### Coluna SUBTIPO
Preencha para entidades do segmento GESTOR/PRESTADOR:
- `GESTOR` — para entidades de gestão pública
- `PRESTADOR` — para entidades prestadoras de serviço

Gestores (preencher como `GESTOR`):
- CODEVASF, GRS, HUCF, SMS-MOC, SRS

Prestadores (preencher como `PRESTADOR`):
- HDG, APAE, GRAPPA, Capelo Gaivota, HSC (Santa Casa), Vovó Clarice

#### Coluna ID_CADEIRA
Preencha os IDs conforme a aba `cadeiras`. Formato:
- `ID1A` / `ID1B` — cadeiras padrão (mesma entidade é titular e suplente)
- `ID-P1-T` / `ID-P1-S` — par de prestadores (entidades distintas)
- `ID-U1-T` / `ID-U1-S` — par de usuários (CLS distintos)

Referência rápida para as 6 cadeiras de PRESTADOR:
```
ID-P1-T  → HDG (titular)
ID-P1-S  → APAE (suplente)
ID-P2-T  → GRAPPA (titular)
ID-P2-S  → Capelo Gaivota (suplente)
ID-P3-T  → Santa Casa / HSC (titular)
ID-P3-S  → Vovó Clarice (suplente)
```

Referência para as 6 cadeiras de USUÁRIO (CLS):
```
ID-U1-T  → CLS Ind (titular) — Amanda Mendes Soares
ID-U1-S  → CLS Ind (suplente) — Terezinha Ramos Cordeiro
ID-U2-T  → CLS Ren (titular) — Emanuela Tomas da Silva Conceição
ID-U2-S  → CLS Ind (suplente) — Wilhas Ferreira   [exceção: CLS Ind na suplente]
ID-U3-T  → CLS JD PR. II (titular) — Joel Francisco Borges
ID-U3-S  → CLS Bl.V/V. Atl (suplente) — Danielle Santos Sousa
```

> ⚠️ O CLS Ind ocupa 3 cadeiras (ID-U1-T, ID-U1-S, ID-U2-S) por exceção — a regra `CLS_MULTIPLAS_CADEIRAS` está configurada com limite 3, então não gerará inconsistência. A presidente é Amanda Mendes Soares.

---

## PASSO 3 — Configurar Regras de Inconsistência

Acesse o **Painel Admin → Regras de Inconsistência** para:

| Regra | O que faz | Parâmetros |
|-------|-----------|-----------|
| `CPF_DUPLICADO` | CPF igual em mais de uma renovação | — |
| `MANDATO_INVALIDO` | Conselheiro com 2º mandato querendo renovar | `mandatos_max` |
| `DADOS_FALTANTES` | Renovação incompleta | — |
| `CNPJ_INVALIDO` | CNPJ com formato inválido | — |
| `DOCS_FALTANTES` | Inscrição com docs ausentes | — |
| `SEM_RESPOSTA` | Entidade sem renovação nem inscrição | — |
| `CLS_MULTIPLAS_CADEIRAS` | CLS Ind com mais cadeiras que o limite | `cls_ind_max=3`, `cls_ind_nome` |
| `PRESTADOR_SEM_PAR` | Cadeira T/S sem o par preenchido | — |
| `TITULAR_EXERCE_DIRECAO` | Titular que também dirige a entidade | — |

Você também pode editar direto na aba `regras_inconsistencias` da planilha — coluna `ativa` aceita `SIM` ou `NÃO`.

---

## PASSO 4 — Configurar Status Manual de Entidades

No **Painel Admin → Status Manual**:
1. Selecione a entidade
2. Escolha o status (sobrescreve o automático)
3. Adicione uma observação (aparece como tooltip ℹ️ no card)
4. Clique em Salvar

Entidades com status manual aparecem com borda roxa e badge "✏️ Manual" na página de Entidades.

---

## PASSO 5 — Health Check

No **Painel Admin → Health Check**, clique em "Rodar Diagnóstico" para verificar:
- ✅ Todas as abas obrigatórias existem
- ✅ Colunas v2 (`ID_CADEIRA`, `SUBTIPO`) presentes
- ✅ Configurações definidas
- ✅ Contagens de dados sem erros
- ⚠️ Avisos de funcionalidades v2 pendentes

Também disponível diretamente via API:
```
https://SUA_URL?action=healthCheck
```

---

## PASSO 6 — Publicar no GitHub Pages

### 6.1 Upload dos arquivos
Faça upload de todos os 6 arquivos HTML no repositório existente.

### 6.2 Commit
```bash
git add .
git commit -m "v2.0 — subtipo, regras controláveis, status manual, health check"
git push
```

---

## Estrutura das Abas (v2)

### Aba `regras_inconsistencias` (NOVA)
```
id | nome | descricao | ativa | severidade | param1_nome | param1_valor | param2_nome | param2_valor
```
- `ativa`: `SIM` ou `NÃO`
- `severidade`: `CRITICO`, `ALERTA` ou `INFO`

### Aba `status_manual` (NOVA)
```
entidade | status_manual | observacao | autor | timestamp
```
- `status_manual`: `COMPLETO`, `PENDENTE`, `IMPEDIDO`, `SEM_RESPOSTA` ou `INCOMPLETO`
- `observacao`: texto livre que aparece como tooltip nos cards

### Aba `cadeiras` (NOVA)
```
ID_CADEIRA | SEGMENTO | SUBTIPO | TIPO_PAR | ENTIDADE_TITULAR | ENTIDADE_SUPLENTE | OBSERVACAO
```
- `TIPO_PAR`: `A/B` (mesma entidade) ou `T/S` (entidades distintas)

---

## Solução de Problemas

### Colunas SUBTIPO / ID_CADEIRA não aparecem
→ Execute `setupConfig2()` no GAS → ele adiciona as colunas automaticamente

### Regras de inconsistência não salvam
→ Verifique se a aba `regras_inconsistencias` existe — execute `setupConfig2()`

### Status manual não aparece
→ Verifique a aba `status_manual` — apague a linha de EXEMPLO se existir

### Health Check mostra "V2 ausente"
→ São avisos, não erros — execute `setupConfig2()` para resolver

---

## Segurança

- CPF, RG e endereços são **mascarados** nas páginas públicas
- Apenas o Painel Admin (senha) exibe dados sensíveis e ferramentas de configuração
- IDs de cadeiras (`ID_CADEIRA`) são apenas internos — não expostos nas páginas públicas
- Troque a senha padrão `cms2024` antes do uso em produção
