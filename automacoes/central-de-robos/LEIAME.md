# Central de Robôs

A Central é um painel no navegador para ver, rodar, parar, agendar e configurar os robôs, sem mexer no código.
Por trás do painel roda o **orquestrador**, um programa leve em segundo plano. Ele dispara os robôs nos horários
configurados e guarda o histórico e os logs de cada execução.

- **Endereço:** http://localhost:8765. Abre **só neste computador** e não fica acessível pela rede.
- **Requisitos:** só o Python, que já está instalado. Não usa nenhuma biblioteca extra.

## Instalação

1. A pasta `central_robos` deve ficar **ao lado** da pasta `01-integracao-api-datacob`:
   ```
   automacoes\
       central-de-robos\
       01-integracao-api-datacob\
   ```
2. Clique duas vezes em **`instalar_inicio_automatico.bat`**. Ele:
   - faz a Central abrir sozinha sempre que você entrar no Windows;
   - **remove as tarefas antigas** "DataCob Diario" e "DataCob Semanal" do Agendador do Windows, porque agora
     quem controla os horários é a Central;
   - abre o painel.
3. Nos outros dias, se a Central estiver fechada, use **`iniciar_central.bat`**.

## O que dá para fazer no painel

- **Cartões dos robôs:**
  - status: rodando, concluído, falhou, interrompido ou na fila;
  - última e próxima execução e a linha atual do log;
  - links para os arquivos gerados, como o painel da carteira;
  - botões **Executar agora** e **Parar**.
- **Execução e log:** log ao vivo e histórico de todas as execuções, com o log de cada uma.
- **Agendamento:**
  - dias da semana e horário, com mais de um horário se quiser;
  - ativar ou pausar o robô;
  - recuperar a execução perdida no mesmo dia;
  - **rodar depois de outro robô** (encadeamento);
  - grupo e tempo máximo de execução.
- **Configurações:** edita o `config.ini` do robô num formulário, usando os comentários do arquivo como ajuda.
  - Senhas não aparecem. Deixar o campo em branco mantém a senha atual.
  - A cada gravação fica uma cópia de segurança em `config.ini.bak`.
- **Cadastro:** inclui novos robôs (pasta, comando e arquivo de configuração) ou altera os existentes.

## Regras do orquestrador

- **Mesmo grupo:** robôs do mesmo grupo nunca rodam ao mesmo tempo. O segundo espera na fila. Os três robôs
  DataCob estão no grupo `datacob`, porque usam o mesmo banco.
- **Execução perdida:** se o computador estava desligado no horário, o robô roda quando a Central abrir, desde
  que seja no mesmo dia. Horários que já tinham passado quando a agenda foi criada ou alterada não disparam.
- **Parar:** a parada é organizada, igual ao Ctrl+C. O robô salva o que já fez e fica como "Interrompido". Se
  não parar em 90 segundos, é encerrado à força.
- **Tempo máximo:** um robô que passar do tempo máximo configurado (padrão de 6 horas) é interrompido.
- **Para os agendamentos funcionarem**, o computador precisa estar ligado, com você logado no Windows. O Outlook
  aberto ajuda no modo rascunho e no modo enviar.

## Robôs já cadastrados

| Robô | Agendamento |
|---|---|
| DataCob – Atualização diária | segunda a sexta, 07:10 |
| DataCob – Resumo semanal | segunda-feira, 10:00 |
| DataCob – Reler recibos de um período | manual, com argumentos `--de AAAA-MM-DD --ate AAAA-MM-DD` |
| Extratos – Consolidação (Arbi, BB e C6) | manual |

## Arquivos

| Arquivo | Para quê |
|---|---|
| `orquestrador.py` | o orquestrador e o servidor do painel |
| `painel.html` | a tela do painel |
| `robos.json` | cadastro dos robôs (criado na primeira execução; editado pelo painel) |
| `painel.db` | histórico das execuções |
| `logs\` | log de cada execução, por robô, e o `central.log` da própria Central |
