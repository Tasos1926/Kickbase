# -*- coding: utf-8 -*-
"""
Created on Thu Nov 11 18:33:29 2021

@author: tasos
"""

from kickbase_api.kickbase import Kickbase
from openpyxl.reader.excel import load_workbook


class Aufstellungshelfer:
    @staticmethod
    def give_password():
        return 'PaokKb26'

    passwort = give_password()
    kickbase = Kickbase()
    user, leagues = kickbase.login("tasos95@hotmail.de", passwort)
    path = "C:/Users/tasos/Dropbox/Kickbase/Aufstellungshelfer.xlsx"

    wb = load_workbook(path)
    ws = wb.sheets[1]
    ws1 = wb.sheets[0]
    ws_niko = wb.sheets[2]

    me = kickbase.league_me(leagues[0])
    alessio = kickbase.league_users(leagues[0])[0]
    samir = kickbase.league_users(leagues[0])[1]
    janni = kickbase.league_users(leagues[0])[2]
    taso = kickbase.league_users(leagues[0])[3]
    kay = kickbase.league_users(leagues[0])[4]
    niko = kickbase.league_users(leagues[0])[5]
    nako = kickbase.league_users(leagues[0])[6]

    kaderwerte = []
    name = []
    positions = []

    my_market_players = []  # My players on market
    my_market_players_names = []  # To find index of a player to sell
    my_players = kickbase.league_user_players(leagues[0], taso.id)  # Players under my profile

    players_niko = kickbase.league_user_players(leagues[0], niko.id)
    name_niko = []
    kaderwerte_niko = []

    budget = int(me.budget)
    market_players = kickbase.market(leagues[0]).players  # All players in market
    anzahl_spieler = len(kickbase.league_user_players(leagues[0], taso.id))

    def __init__(self):
        pass

    def load_all(self):
        self.name.clear()
        self.kaderwerte.clear()
        self.positions.clear()
        self.my_market_players.clear()
        self.my_market_players_names.clear()
        for i in range(self.anzahl_spieler):
            temp = self.kickbase.league_user_players(self.leagues[0], self.taso.id)[i]
            self.name.append(temp.last_name)
            self.positions.append(temp.position)
            self.kaderwerte.append(int(temp.market_value))

        for i in range(len(self.players_niko)):
            temp = self.kickbase.league_user_players(self.leagues[0], self.niko.id)[i]
            self.name_niko.append(temp.last_name)
            self.kaderwerte_niko.append(temp.market_value)

        for i in range(len(self.market_players)):
            if self.market_players[i].user_id != self.taso.id:
                continue
            else:
                self.my_market_players.append(self.market_players[i])
                self.my_market_players_names.append(self.market_players[i].last_name)

    load_all()

    def load(self):
        self.wb = load_workbook(self.path)
        self.ws = self.wb.sheets[1]
        self.ws1 = self.wb.sheets[0]

    def add_all(self):
        for i in range(self.anzahl_spieler):
            if self.my_players[i] in self.market_players:
                continue
            else:
                self.kickbase.add_to_market(self.kaderwerte[i], self.my_players[i], self.leagues[0])

    @staticmethod
    def pri(smt):
        printer1 = smt
        for i in range(len(printer1)):
            print(printer1[i])

    def pri_market(self):
        for i in range(len(self.market_players)):
            print(self.market_players[i].last_name)

    def pri_my(self):
        for i in range(len(self.my_market_players)):
            print(self.my_market_players[i].last_name)

    def update_values(self):
        self.ws1['L1'] = self.budget
        zeile = 4
        spalte_name = "A"
        spalte_wert_vortag = "B"
        spalte_wert = "C"
        index = len(self.kickbase.league_user_players(self.leagues[0], self.taso.id))
        for i in range(index):
            temp1 = spalte_name + str(zeile)
            self.ws[temp1].value = self.name[i]
            temp2 = spalte_wert + str(zeile)
            self.ws[temp2] = self.kaderwerte[i]
            zeile = zeile + 1
        for i in range((index + 1), 22):
            temp1 = spalte_name + str(zeile)
            self.ws[temp1].value = ""
            temp2 = spalte_wert + str(zeile)
            self.ws[temp2].value = ""
            temp3 = spalte_wert_vortag + str(zeile)
            self.ws[temp3] = ""
            zeile = zeile + 1
        self.save()

    def update_offers(self):
        self.ws1['L1'] = self.budget
        zeile = 4
        spalte_name = 'E'
        spalte_offer = 'F'

        for i in range(len(self.my_market_players)):
            temp1 = spalte_name + str(zeile)
            self.ws[temp1] = self.my_market_players[i].last_name
            temp2 = spalte_offer + str(zeile)
            if self.my_market_players[i].offers is None:
                self.ws[temp2] = ""
                zeile = zeile + 1
                continue
            else:
                self.ws[temp2] = int(self.my_market_players[i].offers[0].price)
                zeile = zeile + 1

        for i in range(len(self.my_market_players) + 1, 22):
            temp1 = spalte_name + str(zeile)
            self.ws[temp1] = ""
            temp2 = spalte_offer + str(zeile)
            self.ws[temp2] = ""
            zeile = zeile + 1
        self.save()

    def update_all(self):
        self.ws1['L1'] = self.budget
        zeile = 4
        spalte_name = "A"
        spalte_wert_vortag = "B"
        spalte_wert = "C"
        spalte_name_offers = 'E'
        spalte_offer = 'F'
        index = len(self.kickbase.league_user_players(self.leagues[0], self.taso.id))

        for i in range(index):
            temp1 = spalte_name + str(zeile)
            self.ws[temp1].value = self.name[i]
            temp2 = spalte_wert + str(zeile)
            self.ws[temp2] = self.kaderwerte[i]
            zeile = zeile + 1
        for i in range((index + 1), 22):
            temp1 = spalte_name + str(zeile)
            self.ws[temp1].value = ""
            temp2 = spalte_wert + str(zeile)
            self.ws[temp2].value = ""
            temp3 = spalte_wert_vortag + str(zeile)
            self.ws[temp3] = ""
            zeile = zeile + 1

        zeile = 4
        for i in range(len(self.my_market_players)):
            temp1 = spalte_name_offers + str(zeile)
            self.ws[temp1] = self.my_market_players[i].last_name
            temp2 = spalte_offer + str(zeile)
            if self.my_market_players[i].offers is None:
                self.ws[temp2] = ""
                zeile = zeile + 1
                continue
            else:
                self.ws[temp2] = int(self.my_market_players[i].offers[0].price)
                zeile = zeile + 1

        for i in range(len(self.my_market_players) + 1, 22):
            temp1 = spalte_name_offers + str(zeile)
            self.ws[temp1] = ""
            temp2 = spalte_offer + str(zeile)
            self.ws[temp2] = ""
            zeile = zeile + 1

        zeile = 4
        spalte_name_niko = "A"
        spalte_ep_niko = "B"
        spalte_mw_vortag_niko = "C"
        spalte_wert_niko = "D"
        index = len(self.kickbase.league_user_players(self.leagues[0], self.niko.id))
        for i in range(index):
            temp1 = spalte_name_niko + str(zeile)
            self.ws_niko[temp1].value = self.name_niko[i]
            temp2 = spalte_wert_niko + str(zeile)
            self.ws_niko[temp2] = self.kaderwerte_niko[i]
            zeile = zeile + 1
        for i in range((index + 1), 22):
            temp1 = spalte_name_niko + str(zeile)
            self.ws_niko[temp1].value = ""
            temp2 = spalte_wert_niko + str(zeile)
            self.ws_niko[temp2].value = ""
            temp3 = spalte_ep_niko + str(zeile)
            self.ws_niko[temp3].value = ""
            temp4 = spalte_mw_vortag_niko + str(zeile)
            self.ws_niko[temp4].value = ""
            zeile = zeile + 1

        self.save()

    def remove_and_add(self):
        for i in range(len(self.my_market_players)):
            if self.my_market_players[i].offers is None:
                continue
            elif (self.my_market_players[i].market_value * 1.0025) > self.my_market_players[i].offers[0].price:
                self.kickbase.remove_from_market(self.my_market_players[i], self.leagues[0])
        self.add_all()

    def save(self):
        self.wb.__save__(self.path)

    def sell_player(self, spieler):  # Will sell to first offer
        index_market = self.my_market_players_names.index(spieler)
        index_my_players = self.name.index(spieler)
        index_total = len(self.my_players)
        zeile = index_my_players + 4
        n_zeile = zeile + 1
        spalte_mw_vortag = 'B'

        for i in range(index_my_players, index_total):
            temp1 = spalte_mw_vortag + str(zeile)
            temp2 = spalte_mw_vortag + str(n_zeile)
            self.ws[temp1] = self.ws[temp2].value
            zeile = zeile + 1
            n_zeile = zeile + 1

        offer_id = self.my_market_players[index_market].offers[0].id
        self.kickbase.accept_offer(offer_id, spieler, self.leagues[0])
        self.save()

    def update_values_niko(self):
        zeile = 4
        spalte_name_niko = "A"
        spalte_ep_niko = "B"
        spalte_mw_vortag_niko = "C"
        spalte_wert_niko = "D"
        index = len(self.kickbase.league_user_players(self.leagues[0], self.niko.id))
        for i in range(index):
            temp1 = spalte_name_niko + str(zeile)
            self.ws_niko[temp1].value = self.name_niko[i]
            temp2 = spalte_wert_niko + str(zeile)
            self.ws_niko[temp2] = self.kaderwerte_niko[i]
            zeile = zeile + 1
        for i in range((index + 1), 22):
            temp1 = spalte_name_niko + str(zeile)
            self.ws_niko[temp1].value = ""
            temp2 = spalte_wert_niko + str(zeile)
            self.ws_niko[temp2].value = ""
            temp3 = spalte_ep_niko + str(zeile)
            self.ws_niko[temp3].value_niko = ""
            temp4 = spalte_mw_vortag_niko + str(zeile)
            self.ws_niko[temp4].value = ""
            zeile = zeile + 1
        self.save()

    def rad(self):
        self.remove_and_add()

    def uo(self):
        self.update_offers()

    def uv(self):
        self.update_values()

    def uvn(self):
        self.update_values_niko()

    def ua(self):
        self.update_all()

    def update_changes_values(self):
        zeile = 4
        spalte_mw_vortag_t = 'B'
        spalte_mw_t = 'C'
        spalte_mw_vortag_n = 'C'
        spalte_mw_n = 'D'

        for i in range(21):
            temp1 = spalte_mw_vortag_t + str(zeile)
            temp2 = spalte_mw_t + str(zeile)
            self.ws[temp1].value = self.ws[temp2].value
            temp3 = spalte_mw_vortag_n + str(zeile)
            temp4 = spalte_mw_n + str(zeile)
            self.ws_niko[temp3].value = self.ws_niko[temp4].value
            zeile = zeile + 1
        self.save()

    def ucv(self):
        self.update_changes_values()
