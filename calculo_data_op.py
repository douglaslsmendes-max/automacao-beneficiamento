import datetime

dia = 29 # alterar os dias aqui

dt_fim = (datetime.datetime.now() + datetime.timedelta(days=dia)).strftime("%d.%m.%Y")
print(dt_fim)
