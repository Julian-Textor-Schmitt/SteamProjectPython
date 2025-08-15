import sqlite3, requests, random
import pandas as pd
import re, os, time, sys
from playwright.sync_api import sync_playwright
from datetime import date
'''Esta classe servirá para realizar update and insert no banco de dados
o usuario poderá optar pelos caminhos de atualizar registros no banco de dados
ou inserir campos novos com base no inventário de opções existentes no banco de dados'''


class ManageBd:
    def __init__(self):
        #Call start function
        self.extrair_item_nameid_requests()
        #self.apiUpdate()
        #self.startdef()
    def startdef(self):
        '''This is the main function started by __init__ def.
        
        '''
        msgstart = '''
                    Favor escolha uma opção:
                    1 - Realizar alterações no banco
                    2 - Consultar dados no banco
                    3 - Sair
                    '''
        while True:
            optipt = '1'
            #optipt = input(msgstart)
            if str(optipt) == '1':
                self.managebd()
            elif str(optipt) == '2':
                self.searchbd()
            elif str(optipt) == '3':
                #Quit process
                quit()
    def updatebd(self):
        #Connect to DB
        try:
            con = sqlite3.connect(f'''C:\\Documentos\\GitHub\\Python\\Projeto Steam\\SteamDB.db''')
        except:
            con = sqlite3.connect(f'''C:\\Documentos\\GitHub\\Python\\Projeto Steam\\SteamDB.db''')
        #Set current conection
        cur = con.cursor()
        queryone = '''SELECT ItensDB.nomeitem, ItensDB.linkacesso, iditemdb FROM InventarioItens INNER JOIN ItensDB ON InventarioItens.iditemdb = ItensDB.id WHERE 
        InventarioItens.Status is null OR InventarioItens.Status = 'Aguardando'; '''
        queryone = re.sub('[\n\r]', '',queryone)
        #
        dftoscrap = pd.read_sql(queryone,con)
        dftoscrap = dftoscrap.drop_duplicates(subset=['iditemdb'])
        self.navegador()
        self.acessar_steam()
        # 4 Para linha do dataframe
        for linha in dftoscrap.itertuples():
            if str(linha.linkacesso) == "nan":
                queryupdate = f'''
                    UPDATE InventarioItens SET SteamValues = 0.0 WHERE iditemdb = {linha.id}
                    '''
                self.cur.execute = queryupdate
                continue
            while True:
                try:
                    self.page.goto(str(linha.linkacesso))
                    self.page.wait_for_load_state()
                    steamvalue = self.page.inner_text(r"//div[@id='market_commodity_buyrequests']/span[2]",timeout=2000)
                    try:
                        steamordervalue = self.page.inner_text(r"//div[@id='market_commodity_forsale']/span[2]",timeout=2000)
                        time.sleep(4)
                    except:
                        break
                    time.sleep(4)
                    break
                except:
                    try:
                        if "Não há encomendas ativas" in self.page.inner_text(r"//div[@id='market_commodity_buyrequests']",timeout=2000):
                            steamordervalue = self.page.inner_text(r"//div[@id='market_commodity_forsale']/span[2]",timeout=2000)
                            steamvalue = self.page.inner_text(r"//div[@id='market_commodity_forsale']/span[2]",timeout=2000)
                            time.sleep(4)
                            break
                    except:
                        continue
            today = date.today()
            daynow = today.strftime("%d/%m/%Y")   
            newvbvitem = steamvalue.replace("R$ ", "")
            newvbvitem = newvbvitem.replace(",", ".")
            newvovitem = steamordervalue.replace("R$ ", "")
            newvovitem = newvovitem.replace(",", ".")
            queryupdate = f'''UPDATE InventarioItens SET SteamValues = "{float(newvbvitem)}", OrderValue = "{float(newvovitem)}" WHERE iditemdb = "{linha.iditemdb}"'''
            querytracking = f'''INSERT INTO tracking(ID_steam,date_t,order_val,liquid_val) VALUES ({linha.iditemdb},'{daynow}','{float(newvovitem)}','{float(newvbvitem)}')'''
            #Send query update to DB
            cur.execute(queryupdate)
            cur.execute(querytracking)
            #Commit all inputs and updates to DB
            con.commit()
            print(f'O Valor("{newvbvitem}") do item {linha.nomeitem} foi atualizado no banco.')
        print("Update finalizado!")
        self.browser.close()
        #Close DB connection
        con.close()
    def reportBdCalc(self):
        queryone = '''
        SELECT ItensDB.nomeitem, quantidade, valor, SteamValues FROM InventarioItens
        INNER JOIN ItensDB ON InventarioItens.iditemdb = ItensDB.id
        '''
        print('Acessando banco')
        queryone = re.sub('\n', '',queryone)
        #
        dftoscrap = pd.read_sql(queryone,self.con)
        ivn_Custo = []
        ivn_VLV_und = []
        ivn_VLT =[]
        ivn_VBT = []
        ivn_Lucro_unt =[]
        ivn_Lucro_tot = []
        print('Ajustando os dados')
        for lin2 in dftoscrap.itertuples():
            ivn_Custo.append(float(lin2.quantidade) * float(lin2.valor))
            ivn_VLV_und.append((float(lin2.SteamValues) * 0.9) * 0.95)
            ivn_VLT.append(((float(lin2.SteamValues) * 0.9) * 0.95) *float(lin2.quantidade))
            ivn_VBT.append(float(lin2.SteamValues) *float(lin2.quantidade))
            ivn_Lucro_unt.append(((float(lin2.SteamValues) * 0.9) * 0.95) - float(lin2.valor))
            ivn_Lucro_tot.append((((float(lin2.SteamValues) * 0.9) * 0.95) * float(lin2.quantidade)) - (float(lin2.quantidade) * float(lin2.valor)))
        dftoscrap['SteamValues'] = dftoscrap['SteamValues'].str.replace('.',',')
        dftoscrap['valor'] = dftoscrap['valor'].str.replace('.',',')
        dftoscrap['Custo'] = ivn_Custo
        dftoscrap['VLV_und'] = ivn_VLV_und
        dftoscrap['VLT'] = ivn_VLT
        dftoscrap['VBT'] = ivn_VBT
        dftoscrap['Lucro_unt'] = ivn_Lucro_unt
        dftoscrap[',0'] = ivn_Lucro_tot
        #5# Salvar Data Frame
        print('Relatório exportado na pasta com o nome -- RelatorioBD.xlsx')
        dftoscrap.to_excel("RelatorioBD.xlsx")
#3 Realizar acesso a steam-valve
    def navegador(self):
        self.usersteam = "texupdate"
        #str(input("Favor inserir usuário da Steam: "))
        self.passsteam = f"""pAa%cS%Q*Mv2f$ctuNPtnC6yfCNXz9RT6wuaRP#Y"""
        #str(input("Favor inserir senha da Steam: "))
        self.browser = sync_playwright().start().chromium.launch(headless=False)
        context = self.browser.new_context()
        # Open new page
        self.page = context.new_page()
    def acessar_steam(self):
        # Go to https://steamcommunity.com/market/
        self.page.goto("https://steamcommunity.com/market/")
        # Click #global_action_menu >> text=iniciar sessão
        self.page.click("#global_action_menu >> text=iniciar sessão")
        # Fill input[name="username"]
        #_2GBWeup5cttgbTw8FM3tfx
        div = self.page.locator("div[text=\"Iniciar sessão com o nome de usuário\"]")
        time.sleep(2)
        div.page.fill("input[type=\"text\"]",self.usersteam)
        #self.page.fill("input[class=\"_2eKVn6g5Yysx9JmutQe7WV\"] >> nth=0", self.usersteam)
        # Fill input[name="password"]
        #self.page.fill("input[class=\"_2eKVn6g5Yysx9JmutQe7WV\"] >> nth=1", self.passsteam)
        self.page.fill("input[type=\"password\"]", self.passsteam)
        # Click button:has-text("Iniciar sessão")
        self.page.click("button:has-text(\"Iniciar sessão\")")
        # Input Verify Code
        print("Favor verifique o código de verificação da steam.")
        while True:
            try: 
                self.page.wait_for_load_state()
                steamvalue = self.page.inner_text('button[id="account_pulldown"]',timeout=2000)
                break
            except:
                time.sleep(2)
                continue
        # Press Enter
        # with page.expect_navigation(url="https://steamcommunity.com/market/listings/730/Operation%20Riptide%20Case"):
    def searchbd(self):
        msgsearch = '''
                    Favor escolha uma opção:
                    1 - Exibir estoque inteiro
                    2 - Exportar excel
                    3 - Voltar menu anterior
                    '''
        while True:
            #optipt = input(msgsearch)
            optipt = '1'
            if str(optipt) == '1':
                bdinvt = pd.read_sql('SELECT * FROM InventarioItens',self.con)
                print(bdinvt)
            elif str(optipt) == '2':
                self.reportBdCalc()
            elif str(optipt) == '3':
                self.startdef()
    def managebd(self):
        msginicial = '''
                Insira 1 para update 
                Insira 2 para inserir novo valor
                Insira 3 para voltar menu anterior
                '''
        while True:
            optfstipt = '1'
            #optfstipt = input(msginicial)
            if str(optfstipt) == '1':
                self.updatebd()
            elif str(optfstipt) == '2':
                self.inputnew()
            elif str(optfstipt) == '3':
                self.startdef()
    
    def inputbd(self, typecmd, iditem, quantidade, valoript, dataipt):
        '''This function will request a two-response input type
            it will needed five parameters:'''
        if typecmd == "Update":
            pass
        else:
            strsqlipt = '''INSERT INTO InventarioItens(iditemdb,quantidade,valor,datacompra) 
                            VALUES(?,?,?,?)'''
        valueslis = (int(iditem),int(quantidade), valoript, dataipt)
        self.cur.execute(strsqlipt, valueslis)
    
    def updateAPI(self):
        #Connect to DB
        try:
            con = sqlite3.connect(f'''C:\\Documentos\\GitHub\\Python\\Projeto Steam\\SteamDB.db''')
        except:
            con = sqlite3.connect(f'''C:\\Documentos\\GitHub\\Python\\Projeto Steam\\SteamDB.db''')
        #Set current conection
        self.cur = con.cursor()
        queryone = '''SELECT ItensDB.nomeitem, ItensDB.linkacesso, iditemdb FROM InventarioItens INNER JOIN ItensDB ON InventarioItens.iditemdb = ItensDB.id WHERE 
        InventarioItens.Status is null OR InventarioItens.Status = 'Aguardando'; '''
        queryone = re.sub('[\n\r]', '',queryone)
        #
        dftoscrap = pd.read_sql(queryone,con)
        dftoscrap = dftoscrap.drop_duplicates(subset=['iditemdb'])
        self.navegador()
        self.acessar_steam()
        # 4 Para linha do dataframe
        for linha in dftoscrap.itertuples():
            if str(linha.linkacesso) == "nan":
                queryupdate = f'''
                    UPDATE InventarioItens SET SteamValues = 0.0 WHERE iditemdb = {linha.id}
                    '''
                self.cur.execute = queryupdate
                continue
            while True:
                try:
                    self.page.goto(str(linha.linkacesso))
                    time.sleep(4)
                    self.page.wait_for_load_state()
                    self.page.wait_for_timeout(2000)
                    # Extrai o conteúdo da página
                    html = self.page.content()
                    # Busca o item_nameid usando regex
                    match = re.search(r'Market_LoadOrderSpread\((\d+)\)', html)
                    if match:
                        item_nameid = match.group(1)
                        print(f"Item ID encontrado: {item_nameid}")
                    else:
                        item_nameid = ""
                        print("Item ID não encontrado.")
                    break
                except:
                    continue
            queryupdate = f'''UPDATE ItensDB SET idApi = "{int(item_nameid)}" WHERE ItensDB.id = "{linha.iditemdb}"'''
            #Send query update to DB
            self.cur.execute(queryupdate)
            #Commit all inputs and updates to DB
            con.commit()
            print(f'Foi atualizado no banco.')
    def apiUpdate(self):
        try:
            con = sqlite3.connect(f'''C:\\Documentos\\GitHub\\Python\\Projeto Steam\\SteamDB.db''')
        except:
            con = sqlite3.connect(f'''C:\\Documentos\\GitHub\\Python\\Projeto Steam\\SteamDB.db''')
        #Set current conection
        cur = con.cursor()
        queryone = '''SELECT ItensDB.nomeitem, ItensDB.linkacesso, iditemdb, ItensDB.idApi FROM InventarioItens INNER JOIN ItensDB ON InventarioItens.iditemdb = ItensDB.id WHERE 
        InventarioItens.Status is null OR InventarioItens.Status = 'Aguardando'; '''
        queryone = re.sub('[\n\r]', '',queryone)
        #
        dftoscrap = pd.read_sql(queryone,con)
        dftoscrap = dftoscrap.drop_duplicates(subset=['iditemdb'])
        # 4 Para linha do dataframe
        for linha in dftoscrap.itertuples():
            if str(linha.linkacesso) == "nan":
                queryupdate = f'''
                    UPDATE InventarioItens SET SteamValues = 0.0 WHERE iditemdb = {linha.id}
                    '''
                self.cur.execute = queryupdate
                continue
            else:
                headers = {
                    "Referer": f"{str(linha.linkacesso)}"
                }
                params = {
                    "country": "BR",
                    "currency": "7",
                    "language": "portuguese",
                    "item_nameid": f"{int(linha.idApi)}",  # Substitua pelo ID real
                    "two_factor": "0"
                }
                url = "https://steamcommunity.com/market/itemordershistogram"
                response = requests.get(url, headers=headers, params=params)
                print(response)
                if response.status_code == 200:
                    data = response.json()
                    steamordervalue = data["sell_order_graph"][0][0]
                    print("Menor preço de venda:", data["sell_order_graph"][0][0])
                    steamvalue = data["buy_order_graph"][0][0]
                    print("Maior oferta de compra:", data["buy_order_graph"][0][0])
                else:
                    print("Erro:", response.status_code)
            today = date.today()
            daynow = today.strftime("%d/%m/%Y")   
            newvbvitem = steamvalue.replace("R$ ", "")
            newvbvitem = newvbvitem.replace(",", ".")
            newvovitem = steamordervalue.replace("R$ ", "")
            newvovitem = newvovitem.replace(",", ".")
            queryupdate = f'''UPDATE InventarioItens SET SteamValues = "{float(newvbvitem)}", OrderValue = "{float(newvovitem)}" WHERE iditemdb = "{linha.iditemdb}"'''
            querytracking = f'''INSERT INTO tracking(ID_steam,date_t,order_val,liquid_val) VALUES ({linha.iditemdb},'{daynow}','{float(newvovitem)}','{float(newvbvitem)}')'''
            #Send query update to DB
            cur.execute(queryupdate)
            cur.execute(querytracking)
            #Commit all inputs and updates to DB
            con.commit()

    def extrair_item_nameid_requests(self):
        API_KEY = "4daba028c94c05ba85540cb9031a1cb7"  # substitua pela sua chave real
        try:
            con = sqlite3.connect(f'''C:\\Documentos\\GitHub\\Python\\Projeto Steam\\SteamDB.db''')
        except:
            con = sqlite3.connect(f'''C:\\Documentos\\GitHub\\Python\\Projeto Steam\\SteamDB.db''')
        #Set current conection
        cur = con.cursor()
        queryone = '''SELECT ItensDB.nomeitem, ItensDB.linkacesso, iditemdb, ItensDB.idApi FROM InventarioItens INNER JOIN ItensDB ON InventarioItens.iditemdb = ItensDB.id WHERE 
        InventarioItens.Status is null OR InventarioItens.Status = 'Aguardando'; '''
        queryone = re.sub('[\n\r]', '',queryone)
        #
        dftoscrap = pd.read_sql(queryone,con)
        dftoscrap = dftoscrap.drop_duplicates(subset=['iditemdb'])
        # 4 Para linha do dataframe
        for linha in dftoscrap.itertuples():
            target_url =str(linha.linkacesso)
            scraper_url = f"http://api.scraperapi.com?api_key={API_KEY}&url={target_url}"
            try:
                response = requests.get(scraper_url, timeout=30)
                if response.status_code != 200:
                    print({"error": f"Status {response.status_code}"})
                # Extrai o item_name_id do HTML
                match = re.search(r"Market_LoadOrderSpread\(\s*(\d+)\s*\);", response.text)
                if match:
                    print({"item_name_id": match.group(1)})
                    idApi = int(match.group(1))
                    queryupdate = f'''UPDATE ItensDB SET idApi = "{int(idApi)}" WHERE id = "{linha.iditemdb}"'''
                    cur.execute(queryupdate)
                    con.commit()
                else:
                    print({"error": "item_name_id not found"})
            except Exception as e:
                print ({"error": str(e)})



ManageBd()





