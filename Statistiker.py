# -*- coding: utf-8 -*-
"""
Created on Thu Nov 11 18:33:29 2021

@author: tasos
"""

from kickbase_api.kickbase import Kickbase
from pprint import pprint
from openpyxl.reader.excel import load_workbook


def __give_password__():
    return 'enter Password here'


__passwort__ = __give_password__()
kickbase = Kickbase()
user, leagues = kickbase.login("enter Email here", __passwort__)
__path__ = 'C:/Users/tasos/Dropbox/Kickbase/Kickbase Statistiken 23-24.xlsx'

anz_user = 7

__me__ = kickbase.league_me(leagues[0])
alessio = kickbase.league_users(leagues[0])[0].id
samir = kickbase.league_users(leagues[0])[1].id
janni = kickbase.league_users(leagues[0])[2].id
taso = kickbase.league_users(leagues[0])[3].id
kay = kickbase.league_users(leagues[0])[4].id
niko = kickbase.league_users(leagues[0])[5].id
nako = kickbase.league_users(leagues[0])[6].id
finn = kickbase.league_users(leagues[0])[7].id

alessio_p = kickbase.league_user_stats(leagues[0], alessio)
samir_p = kickbase.league_user_stats(leagues[0], samir)
janni_p = kickbase.league_user_stats(leagues[0], janni)
taso_p = kickbase.league_user_stats(leagues[0], taso)
kay_p = kickbase.league_user_stats(leagues[0], kay)
niko_p = kickbase.league_user_stats(leagues[0], niko)
nako_p = kickbase.league_user_stats(leagues[0], nako)
finn_p = kickbase.league_user_stats(leagues[0], finn)

current_day = kickbase.league_stats(leagues[0]).current_day

match_days = kickbase.league_stats(leagues[0]).match_days

__wb__ = load_workbook(__path__)
__ws_saisons__ = __wb__._sheets[0]


def __switch_matchday_column__(smt):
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


def __switch_user_row_md_p__(user):
    if user == samir:
        return '4'
    if user == niko:
        return '5'
    if user == taso:
        return '6'
    if user == janni:
        return '7'
    if user == nako:
        return '8'
    if user == kay:
        return '9'
    if user == alessio:
        return '10'
    if user == finn:
        return '11'


def write_matchday_points():
    for i in range(anz_user):
        zelle = __switch_matchday_column__(current_day) + __switch_user_row_md_p__(match_days[current_day][i].user_id)
        __ws_saisons__[zelle] = match_days[current_day][i].day_points
    __wb__.save(__path__)


def live_matchday_points(cur_md):
    path_md = kickbase.overview_match_day(leagues[0])
    for i in range(len(path_md)):
        points = 0
        for j in range(len(path_md[i].pl)):
            points = points + path_md[i].pl[j].points
        zelle = __switch_matchday_column__(cur_md) + __switch_user_row_md_p__(path_md[i].user_id)
        if path_md[i].budget < 0:
            __ws_saisons__[zelle] = 0
        else:
            if len(path_md[i].pl) < 11:
                points = points - (11 - len(path_md[i].pl)) * 100
            __ws_saisons__[zelle] = points
    __wb__.save(__path__)


def wmp():
    write_matchday_points()


def lmp(cur_md):
    live_matchday_points(cur_md)


def __switch_user_row_md_a__(user): #assists
    if user == samir:
        return '65'
    if user == niko:
        return '66'
    if user == taso:
        return '67'
    if user == janni:
        return '68'
    if user == nako:
        return '69'
    if user == kay:
        return '70'
    if user == alessio:
        return '71'
    if user == finn:
        return '72'


def __switch_user_row_md_g__(user): #goals
    if user == samir:
        return '55'
    if user == niko:
        return '56'
    if user == taso:
        return '57'
    if user == janni:
        return '58'
    if user == nako:
        return '59'
    if user == kay:
        return '60'
    if user == alessio:
        return '61'
    if user == finn:
        return '62'


def write_matchday_scorer(act_md):
    path_md = kickbase.overview_match_day(leagues[0])

    for i in range(len(path_md)):
        a = 0
        g = 0
        for j in range(len(path_md[i].pl)):
            a = a + path_md[i].pl[j].a
            g = g + path_md[i].pl[j].g

        zelle_a = __switch_matchday_column__(act_md) + __switch_user_row_md_a__(path_md[i].user_id)
        zelle_g = __switch_matchday_column__(act_md) + __switch_user_row_md_g__(path_md[i].user_id)
        '# string1 = str(path_md[i].name) + " " + str(a) + " assists" '
        '# #string2 = str(path_md[i].name) + " " + str(g) + " goals" '
        '# print(string1) '
        '# print(string2) '
        if path_md[i].budget < 0:
            __ws_saisons__[zelle_a].value = 0
            __ws_saisons__[zelle_g].value = 0
        else:
            __ws_saisons__[zelle_a].value = a
            __ws_saisons__[zelle_g].value = g
    __wb__.save(__path__)


def wms(act_md):
    write_matchday_scorer(act_md)


def update_spieltag(cur_md):
    wms(cur_md)
    lmp(cur_md)
    wnh(cur_md)
    wn2h(cur_md)
    wnm(cur_md)
    wns(cur_md)


def ust(cur_md):
    lmp(cur_md)
    wnh(cur_md)
    wn2h(cur_md)
    wnm(cur_md)


def us(cur_md):
    update_spieltag(cur_md)


def __switch_user_row_md_n__(user): #100 points
    if user == samir:
        return '120'
    if user == niko:
        return '121'
    if user == taso:
        return '122'
    if user == janni:
        return '123'
    if user == nako:
        return '124'
    if user == kay:
        return '125'
    if user == alessio:
        return '126'
    if user == finn:
        return '127'


def write_number_hun(cur_md):
    path_md = kickbase.overview_match_day(leagues[0])

    for i in range(len(path_md)):
        num = 0
        for j in range(len(path_md[i].pl)):
            if path_md[i].pl[j].points > 99:
                num += 1

        zelle_n = __switch_matchday_column__(cur_md) + __switch_user_row_md_n__(path_md[i].user_id)

        if path_md[i].budget < 0:
            __ws_saisons__[zelle_n].value = 0
        else:
            __ws_saisons__[zelle_n].value = num
    __wb__.save(__path__)


def wnh(cur_md):
    write_number_hun(cur_md)


def __switch_user_row_md_kw__(user): #Kaderwert
    if user == samir:
        return '130'
    if user == niko:
        return '131'
    if user == taso:
        return '132'
    if user == janni:
        return '133'
    if user == nako:
        return '134'
    if user == kay:
        return '135'
    if user == alessio:
        return '136'
    if user == finn:
        return '137'


def __switch_user_row_md_s11w__(user): #S11Wert
    if user == samir:
        return '95'
    if user == niko:
        return '96'
    if user == taso:
        return '97'
    if user == janni:
        return '98'
    if user == nako:
        return '99'
    if user == kay:
        return '100'
    if user == alessio:
        return '101'
    if user == finn:
        return '102'


def update_kaderwerte(cur_md):
    users = kickbase.league_users(leagues[0])
    '# current_day = kickbase.league_stats(leagues[0]).current_day'
    for i in range(len(users)):
        temp = kickbase.league_user_stats(leagues[0], users[i].id).team_value
        zelle = __switch_matchday_column__(cur_md) + __switch_user_row_md_kw__(users[i].id)
        __ws_saisons__[zelle] = temp
    __wb__.save(__path__)


def update_start11value(cur_md):
    users = kickbase.league_users(leagues[0])
    for i in range(len(users)):
        start11value = 0
        player_ids = []
        temp_id = kickbase.league_users(leagues[0])[i].id
        temp_players_total = kickbase.league_user_players(leagues[0], temp_id, cur_md)
        temp_players_md = kickbase.overview_match_day(leagues[0])[i].pl
        for _ in range(len(temp_players_md)):
            player_ids.append(temp_players_md[_].id)

        for j in range(len(temp_players_total)):
            if temp_players_total[j].id in player_ids:
                temp2 = kickbase.league_user_players(leagues[0], temp_id, cur_md)[j].market_value
                start11value += temp2
                '# print(temp_players_total[j].last_name + "\t" + str(temp2) + "\t" + str(sum))'
            else:
                continue
        zelle = __switch_matchday_column__(cur_md) + __switch_user_row_md_s11w__(users[i].id)
        res = int(start11value / 1000000)
        __ws_saisons__[zelle] = res
    __wb__.save(__path__)


def ups11(cur_md):
    update_start11value(cur_md)


def ukw(cur_md):
    update_kaderwerte(cur_md)


def __switch_user_row_md_2n__(user): #200 points
    if user == samir:
        return '140'
    if user == niko:
        return '141'
    if user == taso:
        return '142'
    if user == janni:
        return '143'
    if user == nako:
        return '144'
    if user == kay:
        return '145'
    if user == alessio:
        return '146'
    if user == finn:
        return '147'


def write_number_2hun(cur_md):
    path_md = kickbase.overview_match_day(leagues[0])

    for i in range(len(path_md)):
        num = 0
        for j in range(len(path_md[i].pl)):
            if path_md[i].pl[j].points > 199:
                num += 1

        zelle_n = __switch_matchday_column__(cur_md) + __switch_user_row_md_2n__(path_md[i].user_id)

        if path_md[i].budget < 0:
            __ws_saisons__[zelle_n].value = 0
        else:
            __ws_saisons__[zelle_n].value = num
    __wb__.save(__path__)


def wn2h(cur_md):
    write_number_2hun(cur_md)


def __switch_user_row_md_m__(user): #Minus points
    if user == samir:
        return '150'
    if user == niko:
        return '151'
    if user == taso:
        return '152'
    if user == janni:
        return '153'
    if user == nako:
        return '154'
    if user == kay:
        return '155'
    if user == alessio:
        return '156'
    if user == finn:
        return '157'


def write_number_minus(cur_md):
    path_md = kickbase.overview_match_day(leagues[0])

    for i in range(len(path_md)):
        num = 0
        for j in range(len(path_md[i].pl)):
            if path_md[i].pl[j].points < 0:
                num += 1

        zelle_n = __switch_matchday_column__(cur_md) + __switch_user_row_md_m__(path_md[i].user_id)

        if path_md[i].budget < 0:
            __ws_saisons__[zelle_n].value = 0
        else:
            __ws_saisons__[zelle_n].value = num
    __wb__.save(__path__)


def wnm(cur_md):
    write_number_minus(cur_md)


def __switch_user_row_md_starter__(user): #Starter
    if user == samir:
        return '75'
    if user == niko:
        return '76'
    if user == taso:
        return '77'
    if user == janni:
        return '78'
    if user == nako:
        return '79'
    if user == kay:
        return '80'
    if user == alessio:
        return '81'
    if user == finn:
        return '82'


def write_number_starter(cur_md):
    path_md = kickbase.overview_match_day(leagues[0])

    for i in range(len(path_md)):
        num = 0
        for j in range(len(path_md[i].pl)):
            if path_md[i].pl[j].mdst == 5:
                num += 1

        zelle_n = __switch_matchday_column__(cur_md) + __switch_user_row_md_starter__(path_md[i].user_id)

        __ws_saisons__[zelle_n].value = num
    __wb__.save(__path__)


def wns(cur_md):
    write_number_starter(cur_md)
