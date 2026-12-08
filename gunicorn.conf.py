# Configuração do servidor no Render (o gunicorn lê este arquivo sozinho).
# 1 processo com várias threads: salvar, atualizar a tela e o robô rodam ao mesmo tempo, sem um esperar o outro,
# e todos compartilham o mesmo cache da planilha (menos leituras no Google e nada de "voltar" dados antigos).
import os

bind = "0.0.0.0:" + os.environ.get("PORT", "10000")
workers = 1
threads = 8
timeout = 120
graceful_timeout = 30
