import sqlite3, time
import pandas as pd
from playwright.sync_api import sync_playwright

class UpdateBdsteam:
    def __init__(self):
        self.usersteam = "texupdate"
        self.passsteam = f"""pAa%cS%Q*Mv2f$ctuNPtnC6yfCNXz9RT6wuaRP#Y"""
        #Get User
        #self.usersteam = str(input("Favor inserir usuário da Steam: "))
        #Get
        #self.passsteam = str(input("Favor inserir senha da Steam: "))
        self.browser = sync_playwright().start().chromium.launch(headless=False)
        context = self.browser.new_context()
        self.page = context.new_page()
        self.acessar_steam()
        bdlinks = self.get_links()
        tipcat = input("Defina um tipo de categoria para esse input")
        self.validarbd(bdlinks,str(tipcat))
    def validarbd(self,dfsql,tipcateg):
        con = sqlite3.connect("SteamDB.db")
        self.cur = con.cursor()
        ctipt=0
        for nlink in dfsql.itertuples():
            retdata = self.buscarbd(str(nlink.Name))
            if retdata == 0:
                self.inputbd(str(nlink.Name),str(nlink.Links),str(tipcateg))
                ctipt = ctipt+1
        con.commit()
        con.close()
        print('Foram realizados %s inputs no banco de dados'%ctipt)
    def buscarbd(self,strbusc):
        strsql = "SELECT count(*) FROM ItensDB WHERE nomeitem = ?"
        self.cur.execute(strsql, (strbusc,))
        data = self.cur.fetchone()[0]
        return data
    
    def inputbd(self,nameitem,linkitem,categitem):
        strsqlipt = '''INSERT INTO ItensDB(nomeitem,linkacesso,categoria) 
                        VALUES(?,?,?)'''
        valueslis = (str(nameitem),str(linkitem),str(categitem))
        self.cur.execute(strsqlipt,valueslis)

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
    def get_links(self):
        self.page.goto("https://steamcommunity.com/market/search?appid=730")
        # Fill in the search bar
        self.page.fill('input[id="findItemsSearchBox"]', input("Insira o termo de pesquisa: "))
        # Click button submit
        self.page.click('input[id="findItemsSearchSubmit"]')
        self.page.wait_for_timeout(3000)
        #Locate the pages final number
        lastpagelink = self.page.locator('span[class="market_paging_pagelink"]').last.inner_text()
        self.page.click('div[data-sorttype="name"]')
        listlinks=[]
        listnames=[]
        lastpage = int(lastpagelink)+1
        for npage in range(lastpage):
            for nrng in range(10):
                reslink = 'a[id="resultlink_'+str(nrng)+'"]'
                resname = 'span[id="result_'+str(nrng)+'_name"]'
                try:
                    listlinks.append(str(self.page.locator(str(reslink)).get_attribute("href",timeout=4000)))
                except:
                    listlinks.append("Blank")
                try:
                    listnames.append(str(self.page.locator(str(resname)).inner_text(timeout=4000)))
                except:
                    listnames.append("Blank")
            self.page.click('span[id="searchResults_btn_next"]')
            self.page.wait_for_timeout(5000)
        finalframe = pd.DataFrame(columns=['Links', 'Name'])
        finalframe['Links'] = listlinks
        finalframe['Name'] = listnames
        finalframe.to_excel("TesteFrame.xlsx")
        self.browser.close()
        return finalframe
runsteam = UpdateBdsteam()