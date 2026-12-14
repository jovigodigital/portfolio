# Candy's Maíra · catálogo digital com painel de gestão

**Cliente:** confeitaria de doces por encomenda (Santo André e região do ABC)
**Entrega:** Jovigo Soluções Digitais

> Os prints foram feitos no **modo demonstração** do próprio sistema, com produtos e preços fictícios.

| Vitrine (desktop) | Vitrine (celular) |
|---|---|
| ![Vitrine](imagens/candys_desktop.png) | <img src="imagens/candys_mobile.png" width="280" alt="Celular"> |

**Painel de gestão**

![Painel](imagens/candys_admin.png)

## Objetivo

Substituir o "manda o cardápio no direct" por um catálogo que a própria cliente atualiza, com pedidos organizados
chegando pelo WhatsApp.

## O que foi entregue

**Vitrine (cliente final)**
- Catálogo por categoria, com destaques, variações de produto (tamanho, sabor) e preço "a partir de".
- **Produtos sazonais** que aparecem e somem sozinhos nas datas configuradas.
- Carrinho e **pedido enviado pelo WhatsApp** com os itens, valores e dados de retirada ou entrega já formatados.
  O pedido também fica registrado no banco.

**Painel (a confeitaria)**
- Login com **usuários e perfis**: *Administrador* (tudo) e *Atendimento* (só pedidos).
- Cadastro de produtos e categorias, ordem de exibição ajustável, disponível ou indisponível com um clique, e
  visível ou fora da vitrine.
- **Upload de fotos com compressão no navegador**, que reduz e recorta antes de enviar.
- Lista de pedidos e ajustes da loja (WhatsApp, textos e regras de entrega).
- **Modo demonstração:** sem servidor configurado, o sistema roda com dados de exemplo salvos no navegador.
  Serve para apresentar a clientes novos.

## Arquitetura

- Front-end em HTML, CSS e JavaScript puros, com a vitrine e o painel compartilhando a mesma camada de dados.
- **Supabase** (PostgreSQL, Auth e Storage) como backend. Só a chave pública fica no navegador, e a segurança fica
  nas **regras de acesso por linha (RLS)** do banco. O pedido é gravado por uma função no banco, que valida os dados e monta os valores a partir do catálogo, e não do que vem do navegador.
- Uma camada de dados com duas implementações e os mesmos métodos: `SupabaseStore` (real) e `DemoStore` (demonstração).

---

*O código-fonte é privado. Esta página mostra o resultado e as decisões do projeto.*
