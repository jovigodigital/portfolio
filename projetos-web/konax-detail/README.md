# KONAX Detail · site institucional

**No ar:** https://konax-site.jovigo.workers.dev
**Cliente:** estética automotiva (restauração de faróis e PPF) em Santo André/SP
**Entrega:** Jovigo Soluções Digitais

| Desktop | Celular |
|---|---|
| ![Desktop](imagens/konax_desktop.png) | <img src="imagens/konax_mobile.png" width="280" alt="Celular"> |

## Objetivo

Gerar pedidos de orçamento pelo WhatsApp e passar credibilidade para um serviço que é vendido pelo resultado visual.

## O que foi entregue

- Página única com serviços, PPF, **comparador de antes e depois** (arrastar para revelar), avaliações, sobre e contato.
- **Formulário de orçamento que abre o WhatsApp** com a mensagem já montada a partir dos campos
  preenchidos, sem precisar de backend.
- Botão de WhatsApp fixo, menu adaptado para celular e imagens em WebP com carregamento sob demanda (lazy loading).
- **Conteúdo separado do código:** textos, fotos, serviços e cores ficam num único arquivo de configuração, então o
  cliente pede uma mudança e ela é feita sem mexer na estrutura.
- SEO básico (title, description, Open Graph, robots), página 404, política de privacidade e aviso de cookies
  alinhado à LGPD.
- **Publicação contínua:** cada envio para a branch `main` publica sozinho no Cloudflare em cerca de 1 minuto.

## Tecnologias

HTML, CSS e JavaScript puros (sem framework), Cloudflare Workers (arquivos estáticos), GitHub e Google Analytics.

---

*O código-fonte é privado. Esta página mostra o resultado e as decisões do projeto.*
