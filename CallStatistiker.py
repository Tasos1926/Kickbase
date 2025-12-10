# -*- coding: utf-8 -*-
"""
Created on Thu Nov 11 18:33:29 2021

@author: tasos
"""

from kickbase_api.kickbase import Kickbase
from pprint import pprint
from openpyxl import workbook
from openpyxl.reader.excel import load_workbook


class Statistiker:

    @staticmethod
    def give_password():
        return 'enter Password here'

    passwort = give_password()
    kickbase = Kickbase()
    user, leagues = kickbase.login("enter Email here", passwort)
    path = 'C:/Users/tasos/Dropbox/Kickbase/Kickbase Statistiken 21-22 - Pivot.xlsx'

    anz_user = 7

    me = kickbase.league_me(leagues[0])
    alessio = kickbase.league_users(leagues[0])[0].id
    samir = kickbase.league_users(leagues[0])[1].id
    janni = kickbase.league_users(leagues[0])[2].id
    taso = kickbase.league_users(leagues[0])[3].id
    kay = kickbase.league_users(leagues[0])[4].id
    niko = kickbase.league_users(leagues[0])[5].id
    nako = kickbase.league_users(leagues[0])[6].id

    alessio_p = kickbase.league_user_stats(leagues[0], alessio)
    samir_p = kickbase.league_user_stats(leagues[0], samir)
    janni_p = kickbase.league_user_stats(leagues[0], janni)
    taso_p = kickbase.league_user_stats(leagues[0], taso)
    kay_p = kickbase.league_user_stats(leagues[0], kay)
    niko_p = kickbase.league_user_stats(leagues[0], niko)
    nako_p = kickbase.league_user_stats(leagues[0], nako)

    current_day = kickbase.league_stats(leagues[0]).current_day

    match_days = kickbase.league_stats(leagues[0]).match_days

    @staticmethod
    def switch_matchday_column(smt):
        if smt == 1:
            return 'B'
        if smt == 2:
            return 'C'
        if smt == 3:
            return 'D'
        if smt == 4:
            return 'E'
        if smt == 5:
            return 'F'
        if smt == 6:
            return 'G'
        if smt == 7:
            return 'H'
        if smt == 8:
            return 'I'
        if smt == 9:
            return 'J'
        if smt == 10:
            return 'K'
        if smt == 11:
            return 'L'
        if smt == 12:
            return 'M'
        if smt == 13:
            return 'N'
        if smt == 14:
            return 'O'
        if smt == 15:
            return 'P'
        if smt == 16:
            return 'Q'
        if smt == 17:
            return 'R'
        if smt == 18:
            return 'S'
        if smt == 19:
            return 'T'
        if smt == 20:
            return 'U'
        if smt == 21:
            return 'V'
        if smt == 22:
            return 'W'
        if smt == 23:
            return 'X'
        if smt == 24:
            return 'Y'
        if smt == 25:
            return 'Z'
        if smt == 26:
            return 'AA'
        if smt == 27:
            return 'AB'
        if smt == 28:
            return 'AC'
        if smt == 29:
            return 'AD'
        if smt == 30:
            return 'AE'
        if smt == 31:
            return 'AF'
        if smt == 32:
            return 'AG'
        if smt == 33:
            return 'AH'
        if smt == 34:
            return 'AI'

    @staticmethod
    def switch_user_row(smt):
        if smt == samir:
            return '4'
        if smt == niko:
            return '5'
        if smt == taso:
            return '6'
        if smt == janni:
            return '7'
        if smt == nako:
            return '8'
        if smt == kay:
            return '9'
        if smt == alessio:
            return '10'

    def write_matchday_points(self):
        wb = load_workbook(path)
        ws_saisons = wb.sheets[0]
        for i in range(anz_user):
            zelle = switch_matchday_column(current_day) + switch_user_row(match_days[current_day][i].user_id)
            ws_saisons[zelle] = match_days[current_day][i].day_points
        self.wb.__save__(path)

    def wmp(self):
        self.write_matchday_points()
