from Solution_file_ia.open import ChatChef
from Solution_telegram import TelegramSend
import win32com.client as win32
from dotenv import load_dotenv
from Solution_bank import Bank
from datetime import datetime
import pdfplumber
import shutil
import os

load_dotenv()
db_user = os.getenv('USER')
db_password = os.getenv('SENHA')
sever = os.getenv('SEVER')
db_name = os.getenv('DATA_BASE')

class PortariaPesagem:

    def __init__(self):
        self.conexao_bd = Bank('Portaria_pesagem')
        self.cursor = self.conexao_bd.bank_connection(f'{db_user}', f'{db_password}', f'{sever}', f'{db_name}')
        self.caminho_pasta = os.path.join(os.getcwd(), 'documentos')
        self.tele = TelegramSend("Portaria_Pesagem")
        self.token = os.getenv('TOKEN')
        self.chat_id = os.getenv('CHAT_ID')
        self.chat_id_rpa = os.getenv('CHAT_ID_RPA')
        self.caminho_destino = os.path.join(os.path.join(os.getcwd(), 'documentos'), 'Feitos')
        self.caminho_erro = os.path.join(os.path.join(os.getcwd(), 'documentos'), 'erros_mover')
        self.outlook = win32.Dispatch('outlook.application')
        self.mapi = self.outlook.GetNamespace("MAPI")
        self.inbox = self.mapi.GetDefaultFolder(6).Folders["Portaria_Extracao de Pesagem"]
        self.lista_email = []
        self.quetion = ChatChef(os.getenv('CHAVE_API'))
        self.pergunta = ["Qual a placa da Carreta?",
                         "Qual o numero do ticket?",
                         "Qual o emissor?",
                         "Qual a Transportadora?",
                         "Qual o item?",
                         "Qual a data e hora do peso final? ",
                         "Qual a data e hora do peso Inicial? ",
                         "QUal o peso Inicial?",
                         "Qual o peso da Pesagem Final?",
                         "Qual o peso liquido?",
                         "Qual o nome do motorista?",
                         "Qual o RG?"]

    def baixar_anexos(self):
        messages = self.inbox.Items.Restrict("[Unread] = True")
        if not messages.Count:
            print("Nenhum novo email encontrado.")
            self.processar_pdfs_ia()
        for self.message in messages:
            if self.message.Subject not in self.lista_email:
                print("nova mensagem recebida: ", self.message.Subject)
            if self.message.SenderEmailAddress != 'ic.paranoa@gmail.com':
                anexos = self.message.Attachments
                if anexos:
                    anexo = anexos[0]
                    if anexo.FileName.endswith('.pdf'):
                        anexo.SaveAsFile(os.path.join(self.caminho_pasta, anexo.FileName))
                        self.message.UnRead = False
        return True


    def processar_pdfs_ia(self):
        arquivos_prontos = []
        arquivos = os.listdir(self.caminho_pasta)

        for arquivo in arquivos:
            if arquivo.endswith('.pdf'):
                arquivos_prontos.append(arquivo)

        # Verificar se há arquivos PDF encontrados
        if not arquivos_prontos:
            print("Nenhum arquivo PDF encontrado.")
            return None
        else:
            print('\n', arquivos_prontos)
            self.extrai_texto_ia(arquivos_prontos)

    def extrai_texto_ia(self, pdf_):
        for arquivo in pdf_:
            try:
                path_full = os.path.join(self.caminho_pasta, arquivo)
                texto_paginas = []
                with pdfplumber.open(path_full) as pdf:
                    for pagina in pdf.pages:
                        texto_paginas.append(
                            pagina.extract_text(x_tolerance=1, y_tolerance=1)
                        )
                texto = "\n".join(texto_paginas)

                partes_ = texto.split("Peso:")
                if len(partes_) >= 3:
                    texto = partes_[0] + "Peso Início:" + partes_[1] + "Peso Fim:" + "Peso:".join(partes_[2:])

                resultado = self.quetion.ask_questions(texto, self.pergunta)

                ticket = int(resultado["Qual o numero do ticket?"])
                print(ticket)
                self.placa_ia = resultado["Qual a placa da Carreta?"]
                emissor_ia = resultado["Qual o emissor?"]
                self.transportadora_ia = resultado["Qual a Transportadora?"]
                item_ia = resultado["Qual o item?"]
                self.item_ia = item_ia.replace("Item:", "").strip()

                data_peso_inicial_ia_ = resultado["Qual a data e hora do peso Inicial? "]
                data_peso_inicial_ia_ = data_peso_inicial_ia_.replace("Data / Hora:", "").strip()
                data_peso_inicial_ia = datetime.strptime(data_peso_inicial_ia_, '%d/%m/%Y %H:%M:%S')

                data_peso_final_ia_ = resultado["Qual a data e hora do peso final? "]
                data_peso_final_ia_ = data_peso_final_ia_.replace("Data / Hora:", "").strip()
                data_peso_final_ia = datetime.strptime(data_peso_final_ia_, '%d/%m/%Y %H:%M:%S')

                peso_inicial_ia = resultado["QUal o peso Inicial?"]
                peso_final_ia = resultado["Qual o peso da Pesagem Final?"]
                self.peso_liquido_ia = resultado["Qual o peso liquido?"]
                motorista_ia = resultado["Qual o nome do motorista?"]
                rg_ia = int(resultado["Qual o RG?"])

                self.salvar_no_banco_ia(ticket, self.placa_ia, self.placa_ia, self.transportadora_ia, emissor_ia,
                                        item_ia, data_peso_inicial_ia, peso_inicial_ia, data_peso_final_ia,
                                        peso_final_ia, self.peso_liquido_ia, motorista_ia, rg_ia)

                self.mover_arquivo(arquivo)

                print(
                    f'Processo Concluído!\n\n'
                    f'A pesagem foi realizada com sucesso.\n'
                    f'- Placa: {self.placa_ia}\n'
                    f'- Transportadora: {self.transportadora_ia}\n'
                    f'- Item: {self.item_ia}\n'
                    f'- Peso Liquido: {self.peso_liquido_ia}\n\n')
                # self.message.UnRead = False

                continue

            except Exception as e:
                print('aquiii', e)
                self.tele.telegram_bot(f"erro ao processar o arquivo {arquivo}, verifique os padroes do PDF",
                                       self.token, self.chat_id_rpa)
                # self.message.UnRead = False
                continue

    def salvar_no_banco_ia(self, cod, placa, veic_cavalo, transportadora, emissor, item, data_hr_inici, pesagem_inic,
                           data_hr_final, pesagem_final, peso_liquido,
                           motorista, rg):
        query = """
            INSERT INTO [rpa].[dbo].[Portaria_Pesagem]
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """
        self.cursor.execute(query, (
            cod, placa, veic_cavalo, transportadora, emissor, item, data_hr_inici, pesagem_inic,
            data_hr_final, pesagem_final, peso_liquido, motorista, rg))
        self.cursor.commit()
        print('finalizado')

    def mover_arquivo(self, arquivo):
        try:
            caminho_completo_origem = os.path.join(self.caminho_pasta, arquivo)
            caminho_completo_destino = os.path.join(self.caminho_destino, arquivo)
            if not os.path.exists(caminho_completo_destino):
                shutil.move(caminho_completo_origem, caminho_completo_destino)
                print(f"movendo {arquivo} para {self.caminho_destino}")
            else:
                print(f"arquivo {arquivo} ja existe no destino, nao movendo.")
                os.remove(caminho_completo_origem)
                print('removi')
        except Exception as erro_mover:
            self.tele.telegram_bot(f'Erro ao mover o arquivo {arquivo}, {erro_mover}', self.token, self.chat_id_rpa)

    def run(self):
        sucesso = self.baixar_anexos()
        if sucesso:
            self.processar_pdfs_ia()


if __name__ == "__main__":
    teste = PortariaPesagem()
    teste.run()



