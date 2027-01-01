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

**Revisão do material (roda no próprio computador, gratuita):** depois que a capa confere, o programa compara o material do laudo com a requisição:

- a requisição é buscada na pasta do caso ou baixada do Galileu; se for escaneada, passa por OCR em português (embutido no PyMuPDF);
- dos dois documentos saem as listas de itens (armas, cartuchos, estojos, projéteis, carregadores) com quantidade e calibre, lidas por regras a partir do modelo do PPe, de ofícios em texto livre e do modelo de laudo do ICRIM;
- as listas são comparadas e o programa aponta terminologia (ex.: "munições deflagradas" que são estojos; "estojos intactos" que são cartuchos), quantidade, calibre, material diferente e categoria sem foto nas legendas do Apêndice Fotográfico;
- se a requisição não for lida, usa o cadastro "Evidências/Vestígios" do Galileu;
- opcionalmente, o **Llama** (modelo `llava-llama3` no **Ollama**, instalado pela opção 5) lê requisições em formato fora do padrão.

Havendo divergência, o laudo não é enviado na hora: no final, o perito decide se envia ou rejeita. Nenhum dado sai do computador.
O login é sempre feito pelo próprio perito na janela do navegador. **O programa não lê nem guarda senhas.**

**Recebimento de ocorrências (opção 7):** o perito informa os números das ocorrências e o programa, para cada uma:

- em **Ocorrências do Setor**, busca pelo número e **recebe** a solicitação;
- em **Ocorrências Não Iniciadas**, **inicia a perícia**;
- baixa o PDF da **requisição** para a pasta do caso (ex.: `...\2026\12-2026\eficiencia\147493\`; a pasta é configurada na opção 8 e pode usar `{ano}` e `{mes}`);
- na janela **LAUDO**, gera o número do laudo (Incluir Laudo → LAUDO EM BRANCO → GERAR DOCUMENTO);
- no final, mostra e salva em CSV a lista **ocorrência → nº do laudo**.

Antes de alterar qualquer coisa, o programa mostra o que vai fazer com cada ocorrência e pede confirmação. Etapas já feitas são puladas, então rodar de novo não duplica laudos.

**Protocolo de entrega (automático; opção 9 para refazer):** no fim de cada envio, o programa gera um PDF em A4 paisagem com os laudos enviados: nº do laudo, ocorrência, destino (unidade requisitante), data de envio e espaço para a data de recebimento e a assinatura do setor de custódia. Os arquivos ficam na pasta `Protocolos`. A opção 9 refaz o protocolo de envios anteriores e pode juntar vários em uma só lista.

## Como usar

1. Baixe o ZIP na página **Releases** (ou em *Code → Download ZIP*) e extraia.
2. Dê dois cliques em **`Enviar laudos ao Galileu.bat`**.
   - Na primeira vez, ele baixa sozinho um Python portátil e as bibliotecas necessárias (cerca de 85 MB, sem precisar de administrador).
3. Na opção **4**, informe a pasta onde ficam os laudos assinados.
4. Use a opção **1** para só conferir, e depois a **2** para enviar confirmando cada laudo.
5. Para receber ocorrências novas e gerar os números de laudo, use a opção **7**.
6. Depois do envio, imprima o protocolo de entrega para a custódia (opção **9** para refazer ou juntar envios).

O passo a passo completo está no **[Tutorial](Tutorial%20-%20Envio%20de%20laudos%20ao%20Galileu.pdf)**.

## Requisitos

- Windows 10/11 com Microsoft Edge.
- Acesso ao Galileu com perfil de perito.
- Para o Llama (opcional): 16 GB de memória e 9 GB livres no disco.
- Laudos em PDF assinados digitalmente, com nome `NÚMERO-ANO` (ex.: `118443-2026_assinado.pdf`) e capa no modelo do ICRIM.

## Estrutura

| Arquivo | Função |
|---|---|
| `Enviar laudos ao Galileu.bat` | Menu principal |
| `sistema/instalar.ps1` | Prepara o ambiente (Python 3.12 portátil + playwright + pymupdf) em `%LOCALAPPDATA%\galileu-automacao` |
| `sistema/enviar_laudos_galileu.py` | Conferência e envio (Playwright + Edge) |
| `sistema/receber_ocorrencias.py` | Recebe, inicia, baixa a requisição e gera o nº do laudo |
| `sistema/protocolo_entrega.py` | Protocolo de entrega do material e laudo à custódia (PDF) |
| `sistema/revisao_material.py` | Revisão do material (OCR + regras; Llama opcional) |
| `sistema/instalar-llama.ps1` | Instala o Ollama e baixa o modelo `llava-llama3` (opcional) |
| `Tutorial - Envio de laudos ao Galileu.pdf/.docx` | Manual do usuário |

## Responsabilidade

O programa só evita erros de anexo (PDF trocado, ano errado, arquivo sem assinatura). A responsabilidade pelo conteúdo do laudo continua sendo do perito. Depois de enviar, confira no Galileu.
