# -*- coding: utf-8 -*-
"""
Created on Thu Nov 11 18:33:29 2021

@author: tasos
"""

from kickbase_api.kickbase import Kickbase
from pprint import pprint
from openpyxl.reader.excel import load_workbook
from datetime import datetime
from datetime import timedelta


def __give_password__():
    return 'enter Password here'


__passwort__ = __give_password__()
kickbase = Kickbase()
user, leagues = kickbase.login("enter Email here", __passwort__)
__path__ = 'C:/Users/tasos/Dropbox/Kickbase/Aufstellungshelfer.xlsx'

__wb__ = load_workbook(__path__)
__python_ws__ = __wb__._sheets[1]
__helfer_ws__ = __wb__._sheets[0]
__niko_ws__ = __wb__._sheets[2]

__me__ = kickbase.league_me(leagues[0])
alessio = kickbase.league_users(leagues[0])[0]
samir = kickbase.league_users(leagues[0])[1]
janni = kickbase.league_users(leagues[0])[2]
taso = kickbase.league_users(leagues[0])[3]
kay = kickbase.league_users(leagues[0])[4]
niko = kickbase.league_users(leagues[0])[5]
nako = kickbase.league_users(leagues[0])[6]
finn = kickbase.league_users(leagues[0])[7]

# Information about my Players
__kaderwerte__ = []
name = []
__positions__ = []
__team__ = []

my_market_players = []  # My players on market
my_market_players_names = []  # To find index of a player to sell
my_players = kickbase.league_user_players(leagues[0], taso.id)  # Players under my profile

players_niko = kickbase.league_user_players(leagues[0], niko.id)
name_niko = []
kaderwerte_niko = []

budget = int(__me__.budget)
budget_niko = kickbase.overview_match_day(leagues[0])[5]
market_players = kickbase.market(leagues[0]).players  # All players in market
list_market_players = []
__anzahl_spieler__ = len(kickbase.league_user_players(leagues[0], taso.id))

__doppelnamen__ = {'Müller', 'Schlotterbeck', 'Nmecha', 'Becker', 'Horn', 'Hofmann', 'Wolf'}


def __load_all__():
    name.clear()
    __kaderwerte__.clear()
    __positions__.clear()
    my_market_players.clear()
    my_market_players_names.clear()
    __team__.clear()
    for i in range(__anzahl_spieler__):
        temp = kickbase.league_user_players(leagues[0], taso.id)[i]
        if temp.known_name is None:
            if temp.last_name in __doppelnamen__:
                name.append(temp.first_name[0] + '. ' + temp.last_name)
            else:
                name.append(temp.last_name)
        else:
            name.append(temp.knownName)
        __positions__.append(temp.position)
        __kaderwerte__.append(int(temp.market_value))
        __team__.append(temp.team_id)

    for i in range(len(players_niko)):
        temp = kickbase.league_user_players(leagues[0], niko.id)[i]
        name_niko.append(temp.last_name)
        kaderwerte_niko.append(temp.market_value)

    for i in range(len(market_players)):
        if market_players[i].known_name is None:
            list_market_players.append(market_players[i].lastName)
        else:
            list_market_players.append(market_players[i].known_name)

        if market_players[i].user_id != taso.id:
            continue
        else:
            my_market_players.append(market_players[i])
            if market_players[i].known_name is None:
                if market_players[i].last_name in __doppelnamen__:
                    my_market_players_names.append(market_players[i].first_name[0] + '. ' + market_players[i].last_name)
                else:
                    my_market_players_names.append(market_players[i].last_name)
            else:
                my_market_players_names.append(market_players[i].known_name)


__load_all__()


def add_all():
    for i in range(__anzahl_spieler__):
        if my_players[i] in market_players:
            continue
        else:
            kickbase.add_to_market(__kaderwerte__[i], my_players[i], leagues[0])


def update_values():
    __helfer_ws__['L1'] = budget
    row = 4
    column_name = "A"
    column_value_day_before = "B"
    column_value = "C"
    index = len(kickbase.league_user_players(leagues[0], taso.id))
    for i in range(index):
        temp1 = column_name + str(row)
        __python_ws__[temp1].value = name[i]
        temp2 = column_value + str(row)
        __python_ws__[temp2] = __kaderwerte__[i]
        row += 1
    for i in range((index + 1), 22):
        temp1 = column_name + str(row)
        __python_ws__[temp1].value = ""
        temp2 = column_value + str(row)
        __python_ws__[temp2].value = ""
        temp3 = column_value_day_before + str(row)
        __python_ws__[temp3] = ""
        row += 1
    __save__()


def update_offers():
    __helfer_ws__['L1'] = budget
    row = 4
    column_name = 'F'
    column_offer = 'G'

    for i in range(len(my_market_players)):
        temp1 = column_name + str(row)


        if my_market_players[i].known_name is None:
            if my_market_players[i].last_name in __doppelnamen__:
                __python_ws__[temp1] = my_market_players[i].first_name[0] + '. ' + my_market_players[i].last_name
            else:
                __python_ws__[temp1] = my_market_players[i].last_name
        else:
                __python_ws__[temp1] = my_market_players[i].knownName
        temp2 = column_offer + str(row)


        if my_market_players[i].offers is None:
            __python_ws__[temp2] = ""
            row += 1
            continue
        elif len(my_market_players[i].offers) > 1:
            value = 0
            ind = len(my_market_players[i].offers)
            for j in range(ind):
                if my_market_players[i].offers[j].price > value:
                    value = my_market_players[i].offers[j].price
            __python_ws__[temp2] = int(value)
            row += 1
        else:
            __python_ws__[temp2] = int(my_market_players[i].offers[0].price)
            row += 1

    for i in range(len(my_market_players) + 1, 22):
        temp1 = column_name + str(row)
        __python_ws__[temp1] = ""
        temp2 = column_offer + str(row)
        __python_ws__[temp2] = ""
        row += 1
    __save__()


def update_all():
    __helfer_ws__['L1'] = budget
    row = 4
    column_name = "A"
    column_value_day_before = "B"
    column_value = "C"
    column_name_offers = 'F'
    column_offer = 'G'
    index = len(kickbase.league_user_players(leagues[0], taso.id))

    for i in range(index):
        temp1 = column_name + str(row)
        __python_ws__[temp1].value = name[i]
        temp2 = column_value + str(row)
        __python_ws__[temp2] = __kaderwerte__[i]
        row += 1
    for i in range((index + 1), 22):
        temp1 = column_name + str(row)
        __python_ws__[temp1].value = ""
        temp2 = column_value + str(row)
        __python_ws__[temp2].value = ""
        temp3 = column_value_day_before + str(row)
        __python_ws__[temp3] = ""
        row += 1

    row = 4
    for i in range(len(my_market_players)):
        temp1 = column_name_offers + str(row)

        if my_market_players[i].known_name is None:
            if my_market_players[i].last_name in __doppelnamen__:
                __python_ws__[temp1] = my_market_players[i].first_name[0] + '. ' + my_market_players[i].last_name
            else:
                __python_ws__[temp1] = my_market_players[i].last_name
        else:
            __python_ws__[temp1] = my_market_players[i].knownName
        temp2 = column_offer + str(row)

        if my_market_players[i].offers is None:
            __python_ws__[temp2] = ""
            row += 1
            continue
        elif len(my_market_players[i].offers) > 1:
            value = 0
            ind = len(my_market_players[i].offers)
            for j in range(ind):
                if my_market_players[i].offers[j].price > value:
                    value = my_market_players[i].offers[j].price
            __python_ws__[temp2] = int(value)
            row += 1
        else:
            __python_ws__[temp2] = int(my_market_players[i].offers[0].price)
            row += 1

    for i in range(len(my_market_players) + 1, 22):
        temp1 = column_name_offers + str(row)
        __python_ws__[temp1] = ""
        temp2 = column_offer + str(row)
        __python_ws__[temp2] = ""
        row += 1

    row = 4
    column_name = 'I'
    spalte_team = 'J'
    index = len(name)

    for i in range(index):
        temp1 = column_name + str(row)
        temp2 = spalte_team + str(row)
        __python_ws__[temp1].value = name[i]
        __python_ws__[temp2].value = int(__team__[i])
        row += 1
    for i in range((index + 1), 22):
        temp1 = column_name + str(row)
        temp2 = spalte_team + str(row)
        __python_ws__[temp1].value = ''
        __python_ws__[temp2].value = ''
        row += 1

    row = 4
    column_name_niko = "A"
    column_ep_niko = "B"
    column_mw_vortag_niko = "C"
    column_wert_niko = "D"
    index = len(kickbase.league_user_players(leagues[0], niko.id))
    for i in range(index):
        temp1 = column_name_niko + str(row)
        __niko_ws__[temp1].value = name_niko[i]
        temp2 = column_wert_niko + str(row)
        __niko_ws__[temp2] = kaderwerte_niko[i]
        row += 1
    for i in range((index + 1), 22):
        temp1 = column_name_niko + str(row)
        __niko_ws__[temp1].value = ""
        temp2 = column_wert_niko + str(row)
        __niko_ws__[temp2].value = ""
        temp3 = column_ep_niko + str(row)
        __niko_ws__[temp3].value = ""
        temp4 = column_mw_vortag_niko + str(row)
        __niko_ws__[temp4].value = ""
        row += 1

    __save__()


def remove_and_add():
    for i in range(len(my_market_players)):
        if my_market_players[i].offers is None:
            continue
        highest_offer = 0
        best_offer = ''
        ind = len(my_market_players[i].offers)
        for j in range(ind):
            if my_market_players[i].offers[j].price > highest_offer:
                highest_offer = my_market_players[i].offers[j].price
                best_offer = my_market_players[i].offers[j]

        try:
            time_offer = best_offer.validUntilDate.replace(tzinfo=None)
            time_now = datetime.utcnow().replace(tzinfo=None)
            time_difference = time_offer-time_now
            if (my_market_players[i].market_value * 1.004) > my_market_players[i].offers[0].price:
                kickbase.remove_from_market(my_market_players[i], leagues[0])
                continue
            elif time_difference < timedelta(seconds=1):
                kickbase.remove_from_market(my_market_players[i], leagues[0])
                continue
            elif my_market_players[i].market_value * 1.009 > highest_offer and time_difference < timedelta(hours=24):
                kickbase.remove_from_market(my_market_players[i], leagues[0])
        finally:
            continue

    add_all()


def __save__():
    __wb__.save(__path__)


def sell_player(player):  # Will sell to the highest offer
    index_market = my_market_players_names.index(player)
    index_my_players = name.index(player)
    index_total = len(my_players)
    row = index_my_players + 4
    n_row = row + 1
    column_mw_day_before = 'B'

    if my_market_players[index_market].offers is None:
        print('No offers')
    else:
        for i in range(index_my_players, index_total):
            temp1 = column_mw_day_before + str(row)
            temp2 = column_mw_day_before + str(n_row)
            __python_ws__[temp1] = __python_ws__[temp2].value
            row += 1
            n_row = row + 1

        value = 0
        offer_id = ''

        for i in range(len(my_market_players[index_market].offers)):
            if my_market_players[index_market].offers[i].price > value:
                offer_id = my_market_players[index_market].offers[i].id
                value = my_market_players[index_market].offers[i].price
        # offer_id = my_market_players[index_market].offers[0].id
        kickbase.accept_offer(offer_id, player, leagues[0])
        __save__()


def sp(smt):
    sell_player(smt)


def update_values_niko():
    row = 4
    column_name_niko = "A"
    column_ep_niko = "B"
    column_mw_vortag_niko = "C"
    column_value_niko = "D"
    index = len(kickbase.league_user_players(leagues[0], niko.id))
    for i in range(index):
        temp1 = column_name_niko + str(row)
        __niko_ws__[temp1].value = name_niko[i]
        temp2 = column_value_niko + str(row)
        __niko_ws__[temp2] = kaderwerte_niko[i]
        row += 1
    for i in range((index + 1), 22):
        temp1 = column_name_niko + str(row)
        __niko_ws__[temp1].value = ""
        temp2 = column_value_niko + str(row)
        __niko_ws__[temp2].value = ""
        temp3 = column_ep_niko + str(row)
        __niko_ws__[temp3].value = ""
        temp4 = column_mw_vortag_niko + str(row)
        __niko_ws__[temp4].value = ""
        row += 1
    __save__()


def rad():
    remove_and_add()


def uo():
    update_offers()


def uv():
    update_values()


def uvn():
    update_values_niko()


def ua():
    update_all()


def update_changes_values():
    row = 4
    column_mw_vortag_t = 'B'
    column_mw_t = 'C'
    column_mw_vortag_n = 'C'
    column_mw_n = 'D'

    for i in range(21):
        temp1 = column_mw_vortag_t + str(row)
        temp2 = column_mw_t + str(row)
        __python_ws__[temp1].value = __python_ws__[temp2].value
        temp3 = column_mw_vortag_n + str(row)
        temp4 = column_mw_n + str(row)
        __niko_ws__[temp3].value = __niko_ws__[temp4].value
        row += 1
    __save__()


def ucv():
    update_changes_values()


def show_vars(smt):
    index = list_market_players.index(smt)
    pprint(vars(kickbase.market(leagues[0]).players[index]))


def show_offers(smt):
    index = list_market_players.index(smt)
    try:
        temp = len(kickbase.market(leagues[0]).players[index].offers)
        for _ in range(temp):
            pprint(vars(kickbase.market(leagues[0]).players[index].offers[_]))
    except:
        print('No offers')


