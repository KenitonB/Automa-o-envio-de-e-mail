import win32com.client as win32 

#Cria o objeto Outlook
outlook = win32.Dispatch('Outlook.Application')

#0 indica que é uma nova mensagem de e-mail
email = outlook.CreateItem(0) 

#Configura as informações do e-mail
email.To = "keniton1@hotmail.com"
#Assunto
email.Subject = "Teste de envio de e-mail" 
#Corpo do e-mail
email.HTMLBody = f"""
<p>Olá, Aqui é o teste de envio de E-mail automatico, da empresa <b>K2B</b></p>
<p>Estamos realizando este teste para certificar nossa lista de contatos.</p>
<p>Abs,</p>
<p>Códigos K2B</p>
""" 

# anexo = "C://Users/joaop/Downloads/arquivo.xlsx" #Caminho do arquivo que será enviado em anexo.
# email.Attachments.Add(anexo)

email.Send()
print("E-mail Enviado")
