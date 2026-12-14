# Central de Robôs

Orquestrador local, com painel no navegador, para **agendar, encadear, executar, parar e acompanhar** os robôs de
automação sem abrir o código. Usa só a biblioteca padrão do Python, sem nenhuma dependência extra.

![Painel da Central de Robôs](imagens/painel_central.png)

## O que faz

- **Agenda** por dia da semana e horário, com vários horários por robô e recuperação da execução perdida se o
  computador estava desligado.
- **Encadeamento:** um robô pode rodar logo depois de outro, por exemplo um relatório que só
  roda depois que a atualização do DataCob termina.
- **Grupos sem concorrência:** robôs do mesmo grupo nunca rodam juntos, porque usam o mesmo banco. O segundo espera na fila.
- **Parar com segurança:** envia o equivalente ao Ctrl+C para o robô gravar o que já fez. Se não parar em 90 s,
  ele é encerrado à força. Também há um **tempo máximo** de execução por robô.
- **Log ao vivo** e histórico de todas as execuções em SQLite.
- **Edição do `config.ini` por formulário**, usando os comentários do próprio arquivo como ajuda. Senhas nunca
  aparecem na tela, e cada gravação guarda uma cópia de segurança.
- **Cadastro de novos robôs** pelo painel: pasta, comando e arquivo de configuração.
- Atende **só em `localhost`**, sem acesso pela rede.

## Como rodar

```bash
python orquestrador.py --abrir      # painel em http://localhost:8765
```

No Windows, `instalar_inicio_automatico.bat` faz a Central abrir junto com o sistema. Detalhes em [LEIAME.md](LEIAME.md).

| Arquivo | Função |
|---|---|
| `orquestrador.py` | agendador, fila, execução dos processos e servidor HTTP do painel |
| `painel.html` | interface (HTML/CSS/JS puro) |
| `robos.json` | cadastro dos robôs (exemplo com os robôs deste portfólio) |
