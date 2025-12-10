# -*- coding: utf-8 -*-
"""
Created on Sat Nov 13 16:50:56 2021

@author: tasos
"""
from dropbox import dropbox_client

#dropbox = dropbox_client()
token = 'sl.A8Pqj4XKSky91no8h0Vp9T1wypr8jW2MnGne4Q3OL1lKjQfDTJKNzPLsR-rbS2K8X12PRSbFHo1WbmrQ61w57m4-5ZC3Hgk_2f4Y_LcYa_kk6eXi8K2vHQv7w9oF8cqv2SS_4C0'
dbx = dropbox_client.Dropbox(token)

def pri():
    for entry in dbx.files_list_folder('').entries:
        print(entry.name)