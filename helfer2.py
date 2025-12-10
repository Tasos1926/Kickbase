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

__me__ = kickbase.league_me(leagues[1])
taso = kickbase.league_users(leagues[0])[3]

# Informationen über meine Spieler
__kaderwerte__ = []
name = []
__positions__ = []
__team__ = []

my_market_players = []  # My players on market
my_market_players_names = []  # To find index of a player to sell
my_players = kickbase.league_user_players(leagues[1], taso.id)  # Players under my profile

budget = int(__me__.budget)
market_players = kickbase.market(leagues[1]).players  # All players in market
__anzahl_spieler__ = len(kickbase.league_user_players(leagues[1], taso.id))


def load_all():
    name.clear()
    __kaderwerte__.clear()
    __positions__.clear()
    my_market_players.clear()
    my_market_players_names.clear()
    __team__.clear()
    for i in range(__anzahl_spieler__):
        temp = kickbase.league_user_players(leagues[1], taso.id)[i]
        name.append(temp.last_name)
        __positions__.append(temp.position)
        __kaderwerte__.append(int(temp.market_value))
        __team__.append(temp.team_id)

    for i in range(len(market_players)):
        if market_players[i].user_id != taso.id:
            continue
        else:
            my_market_players.append(market_players[i])
            my_market_players_names.append(market_players[i].last_name)


load_all()


def add_all():
    for i in range(__anzahl_spieler__):
        if my_players[i] in market_players:
            continue
        else:
            kickbase.add_to_market(__kaderwerte__[i], my_players[i], leagues[1])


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
            time_difference = time_offer - time_now
            if (my_market_players[i].market_value * 1.004) > my_market_players[i].offers[0].price:
                kickbase.remove_from_market(my_market_players[i], leagues[1])
                continue
            elif time_difference < timedelta(seconds=1):
                kickbase.remove_from_market(my_market_players[i], leagues[1])
                continue
            elif my_market_players[i].market_value * 1.009 > highest_offer and time_difference < timedelta(hours=24):
                kickbase.remove_from_market(my_market_players[i], leagues[1])
        finally:
            continue

    add_all()


def rad():
    remove_and_add()
