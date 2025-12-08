import win32com.client as win32 
import datetime

dia_envio = 0 #0 = Segunda-Feira 1 = Terça-Feira 2 = Quarta-Feira 3 = Quinta-Feira 4 = Sexta-Feira 5 = Sábado 6 = Domingo
dia_atual = datetime.datetime.today().weekday()

if dia_atual == dia_envio:
  
    #Cria o objeto Outlook
    outlook = win32.Dispatch('Outlook.Application')

    #0 indica que é uma nova mensagem de e-mail
    email = outlook.CreateItem(0) 

    #Configura as informações do e-mail
    email.To = "keniton1@hotmail.com"
    #Assunto
    email.Subject = f"Verificarção da lista de E-mail" 
    #Corpo do e-mail
    email.HTMLBody = f"""
    <p>Olá, Aqui é o teste de envio de E-mail automatico, da empresa <b>K2B</b>!</p>
    <p>Estamos realizando este teste para validar nossa lista de contatos.</p>
    <p>E-mail automático, não é preciso responder.<p>
    <p>Abs,</p>
    <p>Códigos K2B</p>
    """ 

    #Caminho do arquivo que será enviado em anexo.
    anexo = r"C:\Users\tvqocib\Desktop\Python\email\Kern\test.txt" 
    email.Attachments.Add(anexo)

    email.Send()
    print("E-mail Enviado")

else:
    print("Hoje não é o dia de enviar E-mail.")
