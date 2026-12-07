# Envio automático de laudos ao Galileu

Programa para peritos do ICRIM que automatiza a etapa final do laudo no **Galileu (SSP-MA)**: anexar o PDF assinado, salvar e assinar no sistema. Ele percorre as **Ocorrências em Andamento** do Painel do Perito e faz o que antes era manual, ocorrência por ocorrência: Laudo → Editar laudo → Anexar Documento Gerado → Salvar Documento → Assinar → Sim.

Antes de enviar, o programa **confere se o PDF é do caso certo**. Compara a capa do laudo com os dados do Galileu:

- nº do laudo;
- ocorrência;
- requisição;
- unidade requisitante;
- envolvido;
- assinatura digital.

Se algo não bater, o laudo não é enviado e a divergência entra no relatório final.

**Revisão do material (opcional, com Gemini):** o programa compara o item "Descrição do material examinado" do laudo com quatro fontes:

- a requisição, buscada na pasta do caso ou baixada do Galileu;
- o cadastro de evidências no Galileu;
- as fotos do Apêndice Fotográfico.

Havendo divergência, inclusive de nome (ex.: a autoridade chamou de "cartucho" o que é "estojo"), o laudo não é enviado na hora. No final, o perito decide se envia ou rejeita. Com a revisão ligada, esses dados são enviados ao Gemini (Google).

O login é sempre feito pelo próprio perito na janela do navegador. **O programa não lê nem guarda senhas.**

## Como usar

1. Baixe o ZIP na página **Releases** (ou em *Code → Download ZIP*) e extraia.
2. Dê dois cliques em **`Enviar laudos ao Galileu.bat`**.
   - Na primeira vez, ele baixa sozinho um Python portátil e as bibliotecas necessárias (cerca de 85 MB, sem precisar de administrador).
3. Na opção **4**, informe a pasta onde ficam os laudos assinados.
4. Use a opção **1** para só conferir, e depois a **2** para enviar confirmando cada laudo.

O passo a passo completo está no **[Tutorial](Tutorial%20-%20Envio%20de%20laudos%20ao%20Galileu.pdf)**.

## Requisitos

- Windows 10/11 com Microsoft Edge.
- Acesso ao Galileu com perfil de perito.
- Laudos em PDF assinados digitalmente, com nome `NÚMERO-ANO` (ex.: `118443-2026_assinado.pdf`) e capa no modelo do ICRIM.

## Estrutura

| Arquivo | Função |
|---|---|
| `Enviar laudos ao Galileu.bat` | Menu principal |
| `sistema/instalar.ps1` | Prepara o ambiente (Python 3.12 portátil + playwright + pymupdf) em `%LOCALAPPDATA%\galileu-automacao` |
| `sistema/enviar_laudos_galileu.py` | Conferência e envio (Playwright + Edge) |
| `Tutorial - Envio de laudos ao Galileu.pdf/.docx` | Manual do usuário |

## Responsabilidade

O programa só evita erros de anexo (PDF trocado, ano errado, arquivo sem assinatura). A responsabilidade pelo conteúdo do laudo continua sendo do perito. Depois de enviar, confira no Galileu.
