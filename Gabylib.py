# -*- coding: ISO-8859-1 -*-

import win32com.client as win32, \
    openpyxl as op, \
    customtkinter as ctk, \
    tkinter as tk, \
    threading, \
    PyInstaller.__main__ as Pi, \
    ctypes, \
    pandas as pd, \
    pyodbc
from datetime import date
from tkinter import messagebox
import os
from selenium import webdriver
from selenium.webdriver.edge.options import Options
from time import sleep
from typing import Literal
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.chrome.options import Options
from pathlib import Path
from ctypes import wintypes
from datetime import date, datetime
from openpyxl.utils.dataframe import dataframe_to_rows
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

class CfgCTK:
    '''
    Classe feita pra configurar o customtkinter sem ter que criar vurias linhas
    '''
    
    def __init__(self) -> None:
        
        pass
    @classmethod 
    def Tema(cls, aparencia = "dark" , tema = "dark-blue"):
        '''
        Fun??o que determina o tema em que a janela ser? Setada:
            Aparencia = O modo de apar?ncia decide qual cor ser? escolhida. Pode ser:
                light = Modo claro
                dark = Modo escuro
            tema = Por padr?o, todas as cores s?o definidas pelo tema de cores. 
            Atualmente existem tr?s temas dispon?veis: "blue", "dark-blue" e "green".
        '''

        ctk.set_appearance_mode(aparencia) #Aparencia escuro
        ctk.set_default_color_theme(tema) #Tema: Verde

    @classmethod 
    def Janela(cls, janela: ctk.CTk, Titulo: str, Tamanho = "538x255", Reajustavel = False): # type: ignore
        '''
        Funcao que configura a janela informada
        
        Argumentos:
            janela = A variavel que recebe o objeto ctk.CTK
            Titulo = String que recebe o titulo da Janela
            Tamanho = String em formato 000x000 que recebe as dimencaes da janela desejada.
            Reajustavel = Variavel bool responsuvel por detgerminar se a janela seru reajustuvel ou nuo
        '''
        if not janela: #Ou seja, se nuo tiver nada na variavel "NomeJanela":
            raise ValueError("CfgCTK.Janela = Necessurio fornecer o nome da janela como argumento nomeado 'NomeJanela'.")
        
        janela.title(Titulo) 
        janela.geometry(Tamanho) 
        janela.resizable(width=Reajustavel, height=Reajustavel) 

    @classmethod 
    def Label(cls, label: ctk.CTkLabel, Relx = 0.5, Rely = 0.5, Ancoragem: Literal['nw', 'n', 'ne', 'w', 'center', 'e', 'sw'] = "center", Tamanho_Fonte: int | None = 15):
        '''
        Funcao que configura a Label (Caixa de Texto nao editavel) informada
        
        Argumentos:
            label = A variavel que recebe o objeto ctk.CTKLabel
            Relx = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo X na Janela.
            Rely = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo Y na Janela.
            Ancoragem = String que determina onde a posicao relativa vai valer:
            
                "nw" (North West): Alinha a borda superior esquerda da label com a borda superior esquerda do container.
                
                "n" (North):Alinha a borda superior central da label com a borda superior do container.
                
                "ne" (North East): Alinha a borda superior direita da label com a borda superior direita do container.
                
                "w" (West):Alinha a borda esquerda central da label com a borda esquerda do container.
                
                "center" (Center):Alinha o centro da label com o centro do container, tanto horizontal quanto verticalmente.
                
                "e" (East): Alinha a borda direita central da label com a borda direita do container.
                
                "sw" (South West): Alinha a borda inferior esquerda da label com a borda inferior esquerda do container.
                
                "s" (South): Alinha a borda inferior central da label com a borda inferior do container.
                
                "se" (South East): Alinha a borda inferior direita da label com a borda inferior direita do container.
        '''
        label.place(
            relx=Relx,
            rely= Rely,
            anchor=Ancoragem
        )
        label.configure(
            font=(
                "Arial Nova", 
                Tamanho_Fonte, 
                "bold"
            ),
            anchor=Ancoragem
        )
    
    @classmethod 
    def Botao(cls, botao: ctk.CTkButton, Relx: float | None = 0.5, Rely: float | None = 0.5, Ancoragem: str | None = "center"):
        '''
        Funcao que configura o Botao informado
        
        Argumentos:
            botao = A variavel que recebe o objeto ctk.CTkButton
            Relx = Numero float que determina, em porcentagem, a posicao relativa da Label no eixo X na Janela.
            Rely = Numero float que determina, em porcentagem, a posicao relativa da Label no eixo Y na Janela.
            Ancoragem = String que determina onde a posicao relativa vai valer:
            
                "nw" (North West): Alinha a borda superior esquerda da label com a borda superior esquerda do container.
                
                "n" (North): Alinha a borda superior central da label com a borda superior do container.
                
                "ne" (North East): Alinha a borda superior direita da label com a borda superior direita do container.
                
                "w" (West): Alinha a borda esquerda central da label com a borda esquerda do container.
                
                "center" (Center): Alinha o centro da label com o centro do container, tanto horizontal quanto verticalmente.
                
                "e" (East): Alinha a borda direita central da label com a borda direita do container.
                
                "sw" (South West): Alinha a borda inferior esquerda da label com a borda inferior esquerda do container.
                
                "s" (South): Alinha a borda inferior central da label com a borda inferior do container.
                
                "se" (South East): Alinha a borda inferior direita da label com a borda inferior direita do container.
        '''
        botao.place(
            relx= Relx,
            rely= Rely,
            anchor= Ancoragem
        ) #A posicao relativa do eixo x vai ser igual a 28% e do eixo y vai ser igual a 05%
        botao.configure(
            font=(
                "Arial Nova", 
                15, 
                "bold")
        )
    
    @classmethod 
    def TextBox(cls, textBox: ctk.CTkTextbox, Relx: float | None = 0.5, Rely: float | None = 0.5, Largura: int | None = 30, Altura: int | None = 30, Ancoragem: str | None = "w", Tamanho_Fonte: int | None = 13):
        '''
        Funcao que configura a textBox (Caixa de Texto Editavel) informada
        
        Argumentos:
            textBox = A variavel que recebe o objeto ctk.CTkTextbox
            Relx = Numero float que determina, em porcentagem, a posicao relativa da Label no eixo X na Janela.
            Rely = Numero float que determina, em porcentagem, a posicao relativa da Label no eixo Y na Janela.
            Largura = Inteiro que determina a largura em pixels do container
            Altura = Inteiro que determina a altura em pixels do container
            Ancoragem = String que determina onde a posicao relativa vai valer:
            
                "nw" (North West): Alinha a borda superior esquerda da label com a borda superior esquerda do container.
                
                "n" (North):Alinha a borda superior central da label com a borda superior do container.
                
                "ne" (North East): Alinha a borda superior direita da label com a borda superior direita do container.
                
                "w" (West):Alinha a borda esquerda central da label com a borda esquerda do container.
                
                "center" (Center):Alinha o centro da label com o centro do container, tanto horizontal quanto verticalmente.
                
                "e" (East): Alinha a borda direita central da label com a borda direita do container.
                
                "sw" (South West): Alinha a borda inferior esquerda da label com a borda inferior esquerda do container.
                
                "s" (South): Alinha a borda inferior central da label com a borda inferior do container.
                
                "se" (South East): Alinha a borda inferior direita da label com a borda inferior direita do container.
        '''
        textBox.place( 
            relx= Relx,
            rely= Rely,
            anchor=Ancoragem
        ) # anchor="se" : Posiciona o canto inferior direito do widget no canto inferior direito do container.
        textBox.configure( 
            font=(
                "Arial Nova", 
                Tamanho_Fonte, 
                "bold"),
            width= Largura,
            height= Altura
        )
    
    @classmethod 
    def CheckBox(cls, checkBox: ctk.CTkCheckBox, Relx: float | None = 0.5, Rely: float | None = 0.5, Largura: int | None = 30, Altura: int | None = 30, Ancoragem: str | None = "w"):
        '''
        Funcao que configura a checkBox informada
        
        Argumentos:
            textBox = A variavel que recebe o objeto ctk.CTkCheckBox
            Relx = Numero float que determina, em porcentagem, a posicao relativa da Label no eixo X na Janela.
            Rely = Numero float que determina, em porcentagem, a posicao relativa da Label no eixo Y na Janela.
            Largura = Inteiro que determina a largura em pixels do container
            Altura = Inteiro que determina a altura em pixels do container
            Ancoragem = String que determina onde a posicao relativa vai valer:
            
                "nw" (North West): Alinha a borda superior esquerda da label com a borda superior esquerda do container.
                
                "n" (North):Alinha a borda superior central da label com a borda superior do container.
                
                "ne" (North East): Alinha a borda superior direita da label com a borda superior direita do container.
                
                "w" (West):Alinha a borda esquerda central da label com a borda esquerda do container.
                
                "center" (Center):Alinha o centro da label com o centro do container, tanto horizontal quanto verticalmente.
                
                "e" (East): Alinha a borda direita central da label com a borda direita do container.
                
                "sw" (South West): Alinha a borda inferior esquerda da label com a borda inferior esquerda do container.
                
                "s" (South): Alinha a borda inferior central da label com a borda inferior do container.
                
                "se" (South East): Alinha a borda inferior direita da label com a borda inferior direita do container.
        '''
        checkBox.place( 
            relx= Relx,
            rely= Rely,
            anchor=Ancoragem
        ) # anchor="se" : Posiciona o canto inferior direito do widget no canto inferior direito do container.
        checkBox.configure( 
            width= Largura,
            height= Altura
        )
    
    @classmethod 
    def Esquecer(cls, Lista: list):
        '''
        Fun??o que limpa a posi??o de todos os itens listados
        '''
        for Objeto in Lista:
            try:
                Objeto.place_forget()
            except:
                try:
                    Objeto.grid_forget()
                except:
                    Objeto.pack_forget()
            
    @classmethod    
    def LimparTXB(cls, Lista: list):
        '''
        Fun??o que limpa o conteudo de todas as textbox listadas
        '''
        for Objeto in Lista:
            Objeto.delete("1.0", ctk.END)
    
    @classmethod 
    def Copyright(cls, Janela: ctk.CTk, Nome: str | None = "Gabriela Teixeira"):
        '''
        Fun??o Adiciona o Copyright no final da Janela
        '''
        LBL_Copyright = ctk.CTkLabel(
            master=Janela,
            text= f"* Copyright @ 2024 {Nome} *",
        )
        LBL_Copyright.place(
            relx=0.50,
            rely= 0.97,
            anchor="center"
        )
        LBL_Copyright.configure(
            font=(
                "Arial Nova", 
                12
            ),
            anchor="center",
        )

class CfgTK:
    '''
    Classe feita pra configurar o tkinter sem ter que criar v?rias linhas
    '''
    ChamouTema = False
    def __init__(self) -> None:
        pass
    @classmethod
    def Tema(cls, aparencia = "dark" , tema = "dark-blue"):
        '''
        Fun??o que determina o tema em que a janela ser? Setada:
            Aparencia = O modo de apar?ncia decide qual cor ser? escolhida. Pode ser:
                light = Modo claro
                dark = Modo escuro
            tema = Por padr?o, todas as cores s?o definidas pelo tema de cores. 
            Atualmente existem tr?s temas dispon?veis: "blue", "dark-blue" e "green".
        '''
        cls.ChamouTema = True
        TesteAparencia = aparencia.upper()
        if TesteAparencia == "DARK":
            cls.bkgjanela = "#242424"
            cls.bkgFrame = "#2B2B2B"
            cls.bkgLabel = "#242424"
            cls.frgLabel = "white"
            cls.bkgEntry = "#2B2B2B"
            cls.frgEntry = "white"
            cls.bkgText = "#2B2B2B"
            cls.frgText = "white"
            cls.bkgcheckbox = "#242424"
            cls.frgcheckbox = "white"
        
        elif TesteAparencia == "LIGHT":
            cls.bkgjanela = "#EBF5FF"
            cls.bkgFrame = "#E4EEF8"
            cls.bkgLabel = "#EBF5FF"
            cls.frgLabel = "black"
            cls.bkgEntry = "#E4EEF8"
            cls.frgEntry = "black"
            cls.bkgText = "#E4EEF8"
            cls.frgText = "black"
            cls.bkgcheckbox = "#EBF5FF"
            cls.frgcheckbox = "black"
        else:
            cls.bkgjanela = aparencia
            cls.bkgFrame = "#2B2B2B"
            
            
        TesteTema = tema.upper() 
        if TesteTema == "BLUE":
            cls.bkgBotao = "#107DB2"
            cls.frgBotao = "white"
            cls.abkgBotao = "#14375E"
            cls.afrgBotao = "white"
            #cls.tkfBotao = "#14375E"
        elif TesteTema == "DARK-BLUE":
            cls.bkgBotao = "#2173A6"
            cls.frgBotao = "white"
            cls.abkgBotao = "#14375E"
            cls.afrgBotao = "white"
            #cls.tkfBotao = "#14375E"
        elif TesteTema == "GREEN":
            cls.bkgBotao = "#10B384"
            cls.frgBotao = "#242424"
            cls.abkgBotao = "#106A43"
            cls.afrgBotao = "#242424"
            #cls.tkfBotao = "#106A43"
        else:
            cls.bkgBotao = tema
            cls.frgBotao = "white"
            cls.abkgBotao = "black"
            cls.afrgBotao = "#10B384"
            #cls.tkfBotao = "#106A43"

    @classmethod
    def Janela(cls, janela: tk.Tk, Titulo: str, Tamanho="538x255", Reajustavel=False, Transparente = False, Nivel_Transparecia: float = 0.9):
        
        '''
        Fun??o que configura a janela informada
        '''
        if not janela:
            raise ValueError("CfgTK.Janela = ? necess?rio fornecer o nome da janela como argumento nomeado 'NomeJanela'.")
        
        if not cls.ChamouTema:
            CfgTK.Tema()
        janela.title(Titulo)
        janela.geometry(Tamanho)
        janela.resizable(width=Reajustavel, height=Reajustavel)
        janela.configure(background = cls.bkgjanela)
        if Transparente:
            janela.attributes("-alpha", Nivel_Transparecia)  # Define a transpar?ncia (0.0 a 1.0)
        
    @classmethod   
    def Frame(cls, frame: tk.Frame, Relx = 0.5, Rely = 0.5, Largura: float = 0.3, Altura: float = 0.3):
        '''
        Fun??o que configura o Frame informado
        Relx = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
        relativa do frame no eixo X na Janela.
        
        Rely = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
        relativa do frame no eixo Y na Janela.
        
        Largura = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a largura 
        relativa do frame na Janela.
        
        Altura = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a altura 
        relativa do frame na Janela.
        
        Ancoragem = String que determina onde a posicao relativa vai valer:
            
            "nw" (North West): Alinha a borda superior esquerda da label com a borda superior esquerda do container.
            
            "n" (North): Alinha a borda superior central da label com a borda superior do container.
            
            "ne" (North East): Alinha a borda superior direita da label com a borda superior direita do container.
            
            "w" (West): Alinha a borda esquerda central da label com a borda esquerda do container.
            
            "center" (Center): Alinha o centro da label com o centro do container, tanto horizontal quanto verticalmente.
            
            "e" (East): Alinha a borda direita central da label com a borda direita do container.
            
            "sw" (South West): Alinha a borda inferior esquerda da label com a borda inferior esquerda do container.
            
            "s" (South): Alinha a borda inferior central da label com a borda inferior do container.
            
            "se" (South East): Alinha a borda inferior direita da label com a borda inferior direita do container.
        '''
        if not cls.ChamouTema:
            CfgTK.Tema()
        frame.place(
            relx=Relx, 
            rely=Rely,
            relheight= Altura,
            relwidth= Largura
            )
        frame.configure(background=cls.bkgFrame)
    
    @classmethod 
    def Botao(cls, botao: tk.Button, Relx: float = 0.5, Rely: float = 0.5, Ancoragem: Literal['nw', 'n', 'ne', 'w', 'center', 'e', 'sw'] = "center", Largura: float = 0.25, Altura: float = 0.1, Tamanho_Fonte: int = 15):
        '''
        Funcao que configura o Botao informado
        
        Argumentos:
            botao = A variavel que recebe o objeto ctk.CTkButton
            Relx = Numero float que determina, em porcentagem, a posicao relativa da Label no eixo X na Janela.
            
            Rely = Numero float que determina, em porcentagem, a posicao relativa da Label no eixo Y na Janela.
            
            Largura = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a largura 
            relativa do frame na Janela.
            
            Altura = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a altura 
            relativa do frame na Janela.
            
            Ancoragem = String que determina onde a posicao relativa vai valer:
            
            "nw" (North West): Alinha a borda superior esquerda da label com a borda superior esquerda do container.
            
            "n" (North): Alinha a borda superior central da label com a borda superior do container.
            
            "ne" (North East): Alinha a borda superior direita da label com a borda superior direita do container.
            
            "w" (West): Alinha a borda esquerda central da label com a borda esquerda do container.
            
            "center" (Center): Alinha o centro da label com o centro do container, tanto horizontal quanto verticalmente.
            
            "e" (East): Alinha a borda direita central da label com a borda direita do container.
            
            "sw" (South West): Alinha a borda inferior esquerda da label com a borda inferior esquerda do container.
            
            "s" (South): Alinha a borda inferior central da label com a borda inferior do container.
            
            "se" (South East): Alinha a borda inferior direita da label com a borda inferior direita do container.
        '''
        if not cls.ChamouTema:
            CfgTK.Tema()
        botao.place(
            relx= Relx,
            rely= Rely,
            relwidth=Largura,
            relheight= Altura,
            anchor= Ancoragem
        ) #A posicao relativa do eixo x vai ser igual a 28% e do eixo y vai ser igual a 05%
        botao.configure(
            font=(
                "Arial Nova", 
                15, 
                "bold"),
            background= cls.bkgBotao,
            foreground= cls.frgBotao,
            activebackground=cls.abkgBotao,
            activeforeground=cls.afrgBotao
        )
    
    @classmethod 
    def Label(cls, label: tk.Label, Relx = 0.5, Rely = 0.5, Fonte: str = "Arial Nova", Tamanho_Fonte: int = 13, Ancoragem: Literal['nw', 'n', 'ne', 'w', 'center', 'e', 'sw'] = "w"):
        '''
        Funcao que configura a Label (Caixa de Texto nao editavel) informada
        
        Argumentos:
            label = A variavel que recebe o objeto ctk.CTKLabel
            Relx = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo X na Janela.
            Rely = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo Y na Janela.
            
            Ancoragem = String que determina onde a posicao relativa vai valer:
            
            "nw" (North West): Alinha a borda superior esquerda da label com a borda superior esquerda do container.
            
            "n" (North): Alinha a borda superior central da label com a borda superior do container.
            
            "ne" (North East): Alinha a borda superior direita da label com a borda superior direita do container.
            
            "w" (West): Alinha a borda esquerda central da label com a borda esquerda do container.
            
            "center" (Center): Alinha o centro da label com o centro do container, tanto horizontal quanto verticalmente.
            
            "e" (East): Alinha a borda direita central da label com a borda direita do container.
            
            "sw" (South West): Alinha a borda inferior esquerda da label com a borda inferior esquerda do container.
            
            "s" (South): Alinha a borda inferior central da label com a borda inferior do container.
            
            "se" (South East): Alinha a borda inferior direita da label com a borda inferior direita do container.
        '''
        if not cls.ChamouTema:
            CfgTK.Tema()
        label.place(
            relx=Relx,
            rely= Rely,
            anchor= Ancoragem
        )
        label.configure(
            font=(
                Fonte, 
                Tamanho_Fonte, 
                "bold"
            ),
            foreground= cls.frgLabel,
            background= cls.bkgLabel,
            anchor= Ancoragem
        )
    
    @classmethod
    def Entry(cls, entry: tk.Entry, Relx = 0.5, Rely = 0.5, Fonte: str = "Arial Nova",  Largura: float = 0.3, Altura: float = 0.07, Tamanho_Fonte: int = 15, Ancoragem: Literal['nw', 'n', 'ne', 'w', 'center', 'e', 'sw'] = "w"):
        '''
        Funcao que configura a entry informada
        
        Argumentos:
            entry = A variavel que recebe o objeto tk.Entry
            Relx = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo X na Janela.
            Rely = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo Y na Janela.
            
            Ancoragem = String que determina onde a posicao relativa vai valer:
            
            "nw" (North West): Alinha a borda superior esquerda da label com a borda superior esquerda do container.
            
            "n" (North): Alinha a borda superior central da label com a borda superior do container.
            
            "ne" (North East): Alinha a borda superior direita da label com a borda superior direita do container.
            
            "w" (West): Alinha a borda esquerda central da label com a borda esquerda do container.
            
            "center" (Center): Alinha o centro da label com o centro do container, tanto horizontal quanto verticalmente.
            
            "e" (East): Alinha a borda direita central da label com a borda direita do container.
            
            "sw" (South West): Alinha a borda inferior esquerda da label com a borda inferior esquerda do container.
            
            "s" (South): Alinha a borda inferior central da label com a borda inferior do container.
            
            "se" (South East): Alinha a borda inferior direita da label com a borda inferior direita do container.
        '''
        if not cls.ChamouTema:
            CfgTK.Tema()
        entry.place(
            relx=Relx,
            rely= Rely,
            relwidth=Largura,
            relheight= Altura,
            anchor=Ancoragem # type: ignore
            )
        entry.configure(
            font=(
                Fonte, 
                Tamanho_Fonte, 
                "bold"
            ),
            foreground= cls.frgEntry,
            background= cls.bkgEntry
        )
    
    @classmethod
    def TextBox(cls, textBox: tk.Text, Relx = 0.5, Rely = 0.5, Fonte: str = "Arial Nova", Tamanho_Fonte: int = 12, Largura: float = 0.3, Altura: float = 0.05, Ancoragem: Literal['nw', 'n', 'ne', 'w', 'center', 'e', 'sw'] = "w"):
        '''
        Funcao que configura a TextBox informada
        
        Argumentos:
            textBox = A variavel que recebe o objeto tk.Text
            Relx = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo X na Janela.
            
            Rely = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo Y na Janela.
            
            Largura = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a largura 
            relativa do frame na Janela.
            
            Altura = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a altura 
            relativa do frame na Janela.
            
            Ancoragem = String que determina onde a posicao relativa vai valer:
            
            "nw" (North West): Alinha a borda superior esquerda da label com a borda superior esquerda do container.
            
            "n" (North): Alinha a borda superior central da label com a borda superior do container.
            
            "ne" (North East): Alinha a borda superior direita da label com a borda superior direita do container.
            
            "w" (West): Alinha a borda esquerda central da label com a borda esquerda do container.
            
            "center" (Center): Alinha o centro da label com o centro do container, tanto horizontal quanto verticalmente.
            
            "e" (East): Alinha a borda direita central da label com a borda direita do container.
            
            "sw" (South West): Alinha a borda inferior esquerda da label com a borda inferior esquerda do container.
            
            "s" (South): Alinha a borda inferior central da label com a borda inferior do container.
            
            "se" (South East): Alinha a borda inferior direita da label com a borda inferior direita do container.
        '''
        if not cls.ChamouTema:
            CfgTK.Tema()
        textBox.place(
            relx=Relx,
            rely= Rely,
            relwidth=Largura,
            relheight= Altura,
            anchor=Ancoragem # type: ignore
        )
        textBox.configure(
            font=(
                Fonte, 
                Tamanho_Fonte, 
                "bold"
            ),
            background= cls.bkgText,
            foreground= cls.frgText
        ) 
    
    @classmethod
    def CheckBox(cls, checkbox: tk.Checkbutton, Relx = 0.5, Rely = 0.5, Fonte: str = "Arial Nova", Tamanho_Fonte: int = 15,   Largura: float = 0.3, Altura: float = 0.3, Ancoragem: Literal['nw', 'n', 'ne', 'w', 'center', 'e', 'sw'] = "center"):
        '''
        Funcao que configura a TextBox informada
        
        Argumentos:
            checkbox = A variavel que recebe o objeto tk.Checkbutton,
            Relx = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo X na Janela.
            
            Rely = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a posicao 
            relativa da Label no eixo Y na Janela.
            
            Largura = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a largura 
            relativa do frame na Janela.
            
            Altura = Numero float que determina, em decimal de porcentagem (0.5 = 50%), a altura 
            relativa do frame na Janela.
        '''
        if not cls.ChamouTema:
            CfgTK.Tema()
        checkbox.place(
            relx=Relx,
            rely= Rely,
            relwidth=Largura,
            relheight= Altura,
            anchor=Ancoragem # type: ignore
        )
        checkbox.configure(
            font=(
                Fonte, 
                Tamanho_Fonte, 
                "bold"
            ),
            background= cls.bkgcheckbox,
            foreground= cls.frgcheckbox
            
        ) 
    
    @classmethod 
    def Esquecer(cls, Lista: list):
        '''
        Fun??o que limpa a posi??o de todos os itens listados
        '''
        for Objeto in Lista:
            try:
                Objeto.place_forget()
            except:
                try:
                    Objeto.grid_forget()
                except:
                    Objeto.pack_forget()
            
    @classmethod    
    def LimparTXB(cls, Lista: list):
        '''
        Fun??o que limpa o conteudo de todas as textbox listadas
        '''
        for Objeto in Lista:
            Objeto.delete("1.0", tk.END)
    
    @classmethod 
    def Copyright(cls, Janela: tk.Tk, Nome: str | None = "Gabriela Teixeira"):
        '''
        Fun??o Adiciona o Copyright no final da Janela
        '''
        if not cls.ChamouTema:
            CfgTK.Tema()
        LBL_Copyright = tk.Label(
            master=Janela,
            text= f"* Copyright @ 2024 {Nome} *",
        )
        LBL_Copyright.place(
            relx=0.50,
            rely= 0.97,
            anchor="center"
        )
        LBL_Copyright.configure(
            font=(
                "Arial Nova", 
                12
            ),
            anchor="center",
            foreground= cls.frgLabel,
            background= cls.bkgLabel
        )

class ModDir:
    '''
    Classe voltada a modifica??o de arquivos e pastas
    '''
    def __init__(self) -> None:
        pass
    
    @classmethod 
    def LimparPasta(cls, Caminho):
        '''
        Pega o cminho de uma pasta e limpa todos sos aquivos que est?o la
        '''
        
        for arq in os.listdir(Caminho):
            try:
                arquivo = f"{Caminho}/{arq}"
                os.remove(arquivo) # Funcao da biblioteca OS para remover ARQUIVOS
            except OSError as e:
                
                messagebox.showwarning(title="ERRO",message=f'Erro ao excluir a pasta "{arq}": {e}')
    @classmethod 
    def verificar_acesso(cls, pasta):
        '''
        Verifica se voc? tem permiss?o pra acessar uma pasta
        '''
        
        try:
            if not os.path.isdir(pasta):
                return False
            os.listdir(pasta)
            return True
        except PermissionError:
            return False
    @classmethod 
    def verificar_modificacao(cls, pasta):
        '''
        Verifica se voc? tem permiss?o pra modificar uma pasta
        '''
        
        try:
            Txt = os.path.join(pasta, "teste.txt")
            with open(Txt, "w") as arquivo:
                arquivo.write("Teste")
                arquivo.close()
            os.remove(Txt)
            return True
        
        except PermissionError:
            return False
        
    @classmethod 
    def chamardoc(cls, Pasta_Inicial: str | None = r"/" , Titulo_da_Janela: str | None = "Selecione o arquivo"):
        '''
        Janela popup de sele??o de documentos
        '''
        
        for i in range (3):
            try:
                caminho_do_BD = ctk.filedialog.askopenfilename(
                    initialdir= Pasta_Inicial, 
                    title=Titulo_da_Janela
                )
                break
            except:
                Pasta_Inicial = r"/" 
        return caminho_do_BD
    @classmethod 
    def chamarpasta(cls, Pasta_Inicial: str | None = r"/" , Titulo_da_Janela: str | None = "Selecione a Pasta"):
        '''
        Janela popup de sele??o de de pasta
        '''
        
        caminho_da_Pasta = ctk.filedialog.askdirectory(
            initialdir= Pasta_Inicial,
            mustexist= True,
            title= Titulo_da_Janela
        )
        return caminho_da_Pasta
    
    @classmethod
    def CriarPasta(cls, Caminho: str | None):
        '''
        Cria pasta no diretório desejado
        '''
        if Caminho == None:
            Caminho = ModDir.chamarpasta()
        # Verifica se o diretório não existe
        if not os.path.exists(Caminho):
            # Cria o diretório (pasta)
            os.makedirs(Caminho)
        return Caminho
    
    @classmethod
    def Existe(cls, CaminhoPasta: str):
        if os.path.exists(CaminhoPasta):
            return True
        return False
        
    @classmethod 
    def Mensagem(cls, mensagem: str | None = "", titulo: str | None = "", tipo: str | None = "Aviso"):
        '''
        Funcao retorna uma mensagem na tela
        
        Atrubutos:
            mensagem = Mensagem que deseja passar
            titulo = O titulo da janela que apareceru a mensagem
            tipo = tipo da mensagem. Os tipos podem ser:
                Aviso = Mostra uma mensagem de Aviso (padruo)
                Questuo = Pergunta algo
                Informacao = Mostra uma mensagem de informacao
                Sim/Nuo = Faz uma questuo, retorna verdadeiro se resposta for "sim"
                Ok/Cancelar = Pergunta se a operacao deve prosseguir.Retorna verdadeiro se a resposta for "Ok" 
        '''
        temp_janela = tk.Tk()
        temp_janela.withdraw()
        temp_janela.attributes("-topmost", True)
        match tipo:
            case "Aviso":
                
                messagebox.showwarning(title= titulo, message=mensagem, parent = temp_janela)
            case "Questuo":
                messagebox.askquestion(title= titulo, message=mensagem, parent = temp_janela)
            case "Informacao":
                messagebox.showinfo(title= titulo, message=mensagem, parent = temp_janela)
            case "Sim/Nuo":
                retorno = messagebox.askyesno(title= titulo, message=mensagem, parent = temp_janela)
                temp_janela.destroy()
                return retorno
            case "Ok/Cancelar":
                retorno = messagebox.askokcancel(title= titulo, message=mensagem, parent = temp_janela)
                temp_janela.destroy()
                return retorno
        temp_janela.destroy()
    
    @classmethod
    def CriarExec(cls, Nome: str = "", Arquivo: str = "", CaminhoSave: str = "", Icon_Path: str = ""):
        if Arquivo == "":
            CaminhoPadrao = r"C:\Users\jlopes\Documents\Programas\ESTUDOS\PYTHON"
            if not os.path.exists(CaminhoPadrao):
                CaminhoPadrao = r"/"
            Arquivo = ModDir.chamardoc(Pasta_Inicial= CaminhoPadrao, Titulo_da_Janela="Selecione o arquivo Python")
        if CaminhoSave == "":
            CaminhoSave = r"C:\Users\jlopes\Documents\Programas\ESTUDOS\EXECUTAVEIS"
            if not os.path.exists(CaminhoSave):
                CaminhoSave = ModDir.chamarpasta(Titulo_da_Janela="Selecione o arquivo Python")
        
        PastaPrograma = os.path.join(CaminhoSave, Nome.upper())
        if os.path.exists(PastaPrograma):
            ModDir.LimparPasta(PastaPrograma)
        OndeSalvar = ModDir.CriarPasta(PastaPrograma)
        Lista = [
            Arquivo,
            '--onefile',
            f'--distpath={OndeSalvar}', 
            '--clean'
        ]
        #Icone = input("O Arquivo tem Icone? (s/n)\n")

        Tkinter = False
        Print = False

        with open(Arquivo, 'r', encoding='ISO-8859-1') as arquivo:
            # Ler todas as linhas do arquivo
            Linhas = arquivo.readlines()
            
            for Linha in Linhas:
                if 'tkinter' in Linha or 'customtkinter' in Linha or 'tk.' in Linha or 'ctk.' in Linha:
                    Tkinter = True
                if 'print' in Linha:
                    Print = True
                    
            arquivo.close()
        
        if Nome != "":
            Lista.append(f'--name={Nome}')
        if not Print:
            Lista.append('--noconsole')         
        if Tkinter:
            Lista.append('--windowed')
        if Icon_Path != "":
            if os.path.exists(Icon_Path):
                Lista.append(f'--icon={Icon_Path}')
        
        Pi.run(Lista)

class Sap:
    
    def __init__(self) -> None:
        pass
    
    @classmethod 
    def AbrirSAP(cls, arquivo_sap):
        '''
        Funcao que abre o SAP pelo Edge
        '''
        for i in range(0,9):
            try:
                #edge_driver_path = "
                #___Acessando o navegador_______
                Edge = CtrlSis.IniciarEdge()
                sleep(1)
                Edge.get('http://portalprdci.ti.sabesp.com.br:50900/irj/servlet/prt/portal/prtroot/pcd!3aportal_content!2fevery_user!2fgeneral!2fdefaultAjaxframeworkContent!2fcom.sap.portal.standalonecontentarea?NavigationTarget=navurl%3A%2F%2F99f8cd45e3705ab0fcd957bf53300d92&ExecuteLocally=true&CurrentWindowId=WID1713209042837&supportInitialNavNodesFilter=true&PrevNavTarget=navurl%3A%2F%2Fe20a94bf5bcce103994713b658bfb982&NavMode=1')
                sleep(10)
                try:
                    Edge.close()
                except Exception as e:
                    pass
                #___Acessando o navegador_______
                os.startfile(arquivo_sap)
                sleep(2)
                break
                
            except OSError as e:
                ModDir.Mensagem(f"\n\n{e}")
                pass
    
    @classmethod 
    def TesteJanelaSAP(cls, NomeJanelaSAP: str = "SAP Easy Access"):
        '''
        Testa se o SAP ta aberto
        '''
        

        # Defina a constante HWND_SAPGUI
        HWND_SAPGUI = ctypes.c_int(0x00FFFEFE)

        # Verifique se a janela do SAP est? aberta
        hwnd = ctypes.windll.user32.FindWindowW(None, NomeJanelaSAP)
        if hwnd != 0:
            return True
        else:
            return False
    
    @classmethod
    def TesteJanelaSAPLogon(cls, NomeParcialJanela: str = "SAP Logon"):
        '''
        Testa se uma janela que contenha NomeParcialJanela no título está aberta
        '''
        

        # Define as assinaturas das funções da user32.dll que iremos usar
        EnumWindows = ctypes.windll.user32.EnumWindows
        EnumWindowsProc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.POINTER(ctypes.c_int), ctypes.POINTER(ctypes.c_int))
        GetWindowText = ctypes.windll.user32.GetWindowTextW
        GetWindowTextLength = ctypes.windll.user32.GetWindowTextLengthW
        hWndList = []

        def foreach_window(hwnd, lParam):
            length = GetWindowTextLength(hwnd)
            if length > 0:
                buffer = ctypes.create_unicode_buffer(length + 1)
                GetWindowText(hwnd, buffer, length + 1)
                if NomeParcialJanela in buffer.value:
                    hWndList.append(hwnd)
            return True

        # Enumera todas as janelas e aplica a função foreach_window a cada uma delas
        EnumWindows(EnumWindowsProc(foreach_window), 0)

        return len(hWndList) > 0

    @classmethod
    def FecharSAP(cls, session):
        '''
        Funcao que fecha o SAP
        '''
        MandarMensagem = ctypes.windll.user32.SendMessageW
        # Definir a mensagem WM_CLOSE
        WM_CLOSE = 0x0010
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
        session.findById("wnd[0]").sendVKey (0)
        SapLogon = CtrlSis.AcharJanela("SAP Logon")
        if SapLogon:
            sleep(1)
            MandarMensagem(SapLogon, WM_CLOSE, 0, 0)
    
    @classmethod        
    def IniciarSAP(cls): 
        '''
        Funcaoo que inicia o SAP
        '''
        SapAberto = Sap.TesteJanelaSAP()
        
        if SapAberto == False:
            PastaDownloads = Path(os.path.join(os.getenv('USERPROFILE'), 'Downloads'))
            Sap.AbrirSAP(os.path.join(PastaDownloads,"tx.sap"))
        #___Inicializacao do SAP________
        SapGuiAuto  = win32.GetObject("SAPGUI")
        cls.application = SapGuiAuto.GetScriptingEngine
        connection = cls.application.Children(0)
        session    = connection.Children(0)
        return session
        #___Inicializacao do SAP________
        
    @classmethod 
    def VoltarInicio(cls, session):
        '''
        Fun??o que volta ? pagina inicial do SAP
        '''
        for i in range(2):
            session.findById("wnd[0]/tbar[0]/btn[12]").press()

class CtrlSis:
    '''
    Classe voltada para manipula??o de itens dentro do sistema Windows
    '''
    def __init__(self) -> None:
         pass
    
    @classmethod
    def IniciarEdge(cls, Segundo_Plano: bool = False):
    #___Acessando o navegador_______
        ComEdge = False
        for i in range(20):
            try:
                PATH_Webdriver_Edge = EdgeChromiumDriverManager().install()
                if os.path.exists(PATH_Webdriver_Edge):
                    servico = webdriver.EdgeService(executable_path= PATH_Webdriver_Edge)
                    if Segundo_Plano:
                        options = webdriver.EdgeOptions()
                        edge_prefs = {
                            "download.prompt_for_download": False,  # Não perguntar onde salvar
                            "download.directory_upgrade": True,
                            "safebrowsing.enabled": False,  # Desativa a verificação de segurança
                            "safebrowsing.disable_download_protection": True  # Desativa a proteção de download
                        }
                        options.use_chromium = True
                        options.add_experimental_option("prefs", edge_prefs)
                        options.add_argument('--headless')
                        Edge = webdriver.Edge(options=options, service=servico)
                        ComEdge = True
                        break
                    else:
                        options = webdriver.EdgeOptions()
                        edge_prefs = {
                            "download.prompt_for_download": False,  # Não perguntar onde salvar
                            "download.directory_upgrade": True,
                            "safebrowsing.enabled": False,  # Desativa a verificação de segurança
                            "safebrowsing.disable_download_protection": True  # Desativa a proteção de download
                        }
                        options.use_chromium = True
                        options.add_experimental_option("prefs", edge_prefs)
                        Edge = webdriver.Edge(options=options, service=servico)
                        ComEdge = True
                        break
            except Exception as e:
                print(e)
                pass
        if ComEdge:
            return Edge
        else:
            ModDir.Mensagem("Erro ao abrir o Edge. Verifique sua conexão com a internet.")
    @classmethod 
    def TestarElemento(cls, Navegador: any, Xpath: str):
        while True:
            try:
                Teste = WebDriverWait(Navegador, 2)
                Elemento = Teste.until(EC.visibility_of_element_located((By.XPATH, Xpath)))
                break
            except:
                print("Erro ao localizar Elemento")
            
        return Elemento
        
    
    @classmethod    
    def IniciarChrome(cls, Segundo_Plano: bool = False):
        while True:
            try:
                PATH_Webdriver_Chrome = webdriver.Chrome(ChromeDriverManager().install())
                if os.path.exists(PATH_Webdriver_Chrome):
                    servico = webdriver.ChromeService(executable_path= PATH_Webdriver_Chrome)
                    if Segundo_Plano:
                        chrome_options = Options()
                        chrome_options.add_argument('--headless')
                        chrome_options.add_argument('--disable-gpu')
                        chrome_options.add_argument('--no-sandbox')
                        chrome_options.add_argument('--disable-dev-shm-usage')
                        break
                    else:
                        Chrome = webdriver.Chrome(service=servico, options=chrome_options)
                        break
            except:
                ModDir.Mensagem("Não foi possivel localizar arquivo do Webdriver", "Erro")
                PATH_Webdriver_Chrome = ModDir.chamardoc(Titulo_da_Janela="Selecione o caminho do Webdriver do Chrome")
        return Chrome
        
    @classmethod 
    def Thread(cls, funcao):
        '''
        Permite rodar aplicativos em segundo plano
        '''
        
        thread = threading.Thread(target=funcao)
        thread.start()
    
    @classmethod 
    def AcharJanela(cls, Titulo_Janela: str):
        '''
        Encontra a primeira janela cujo título contenha Titulo_Janela
        '''
        # Definir as assinaturas das funções da user32.dll que vamos usar
        EnumJanelas = ctypes.windll.user32.EnumWindows
        EnumJanelasProc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.POINTER(ctypes.c_int), ctypes.POINTER(ctypes.c_int))
        PegarTituloJanela = ctypes.windll.user32.GetWindowTextW
        PegarTamanhoTituloJanela = ctypes.windll.user32.GetWindowTextLengthW
        hWndList = []

        def paracadajanela(hwnd, lParam):
                length = PegarTamanhoTituloJanela(hwnd)
                if length > 0:
                    buffer = ctypes.create_unicode_buffer(length + 1)
                    PegarTituloJanela(hwnd, buffer, length + 1)
                    if Titulo_Janela in buffer.value:
                        hWndList.append(hwnd)
                        return False  # Parar enumeração após encontrar a primeira janela correspondente
                return True

        # Enumera todas as janelas e aplica a função paracadajanela a cada uma delas
        EnumJanelas(EnumJanelasProc(paracadajanela), 0)

        return hWndList[0] if hWndList else None
        #return True if hWndList else None
    
    @classmethod 
    def VerificarJanela(cls, Titulo_Janela: str):
        Verificacao = CtrlSis.AcharJanela(Titulo_Janela)
        if Verificacao:
            return True
        return False
        
    @classmethod 
    def TestarJanela(cls, Titulo_Janela: str):
        '''
        Encontra a primeira janela cujo título contenha Titulo_Janela e retorna True se ela existir
        '''
        # Definir as assinaturas das funções da user32.dll que vamos usar
        EnumJanelas = ctypes.windll.user32.EnumWindows
        EnumJanelasProc = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.POINTER(ctypes.c_int), ctypes.POINTER(ctypes.c_int))
        PegarTituloJanela = ctypes.windll.user32.GetWindowTextW
        PegarTamanhoTituloJanela = ctypes.windll.user32.GetWindowTextLengthW
        hWndList = []

        def paracadajanela(hwnd, lParam):
                length = PegarTamanhoTituloJanela(hwnd)
                if length > 0:
                    buffer = ctypes.create_unicode_buffer(length + 1)
                    PegarTituloJanela(hwnd, buffer, length + 1)
                    if Titulo_Janela in buffer.value:
                        hWndList.append(hwnd)
                        return False  # Parar enumeração após encontrar a primeira janela correspondente
                return True

        # Enumera todas as janelas e aplica a função paracadajanela a cada uma delas
        EnumJanelas(EnumJanelasProc(paracadajanela), 0)

        return True if hWndList else False
    
    @classmethod
    def VerificarPosicaoETamanho(cls, Titulo_Janela: str, x: int, y: int, Largura: int, Altura: int):
        '''
        Verifica se uma janela que contenha Titulo_Janela no título está em uma posição e tamanho específicos
        '''
        GetWindowRect = ctypes.windll.user32.GetWindowRect
        hwnd = CtrlSis.AcharJanela(Titulo_Janela)
        if hwnd:
            rect = RECT()
            GetWindowRect(hwnd, ctypes.byref(rect))
            Largura_Janela= rect.right - rect.left
            Altura_Janela = rect.bottom - rect.top
            Esquerda = rect.left
            Topo = rect.top
            if Esquerda == x and Topo == y and Largura_Janela== Largura and Altura_Janela == Altura:
                return True
        return False
    
    @classmethod
    def VerificarTamanho(cls, Titulo_Janela: str, Largura: int, Altura: int):
        '''
        Verifica se uma janela que contenha Titulo_Janela no título está em um tamanho específicos
        '''
        GetWindowRect = ctypes.windll.user32.GetWindowRect
        hwnd = CtrlSis.AcharJanela(Titulo_Janela)
        if hwnd:
            rect = RECT()
            GetWindowRect(hwnd, ctypes.byref(rect))
            Largura_Janela= rect.right - rect.left
            Altura_Janela = rect.bottom - rect.top
            Esquerda = rect.left
            Topo = rect.top
            if Largura_Janela== Largura and Altura_Janela == Altura:
                return True
        return False
    
    @classmethod
    def PegarLocalETamanhoJanela(cls, Titulo_Janela: str):
        '''
        Retorna a posição (x, y) e tamanho (largura, altura) da janela que contenha Titulo_Janela no título
        '''
        GetWindowRect = ctypes.windll.user32.GetWindowRect
        hwnd = CtrlSis.AcharJanela(Titulo_Janela)
        if hwnd:
            rect = RECT()
            GetWindowRect(hwnd, ctypes.byref(rect))
            Largura_Janela= rect.right - rect.left
            Altura_Janela = rect.bottom - rect.top
            x = rect.left
            y = rect.top
            return (x, y, Largura_Janela, Altura_Janela)
        # Exemplo de atribuição da lista na variavel:
        # window_info = PegarLocalETamanhoJanela('Titulo')
        # x, y, Largura, Altura = window_info
        return None
    
    @classmethod
    def GetTimeAgora(cls): 
        
        agora = datetime.now() 
        return agora.strftime("%H:%M:%S")

class Mod:
    '''
    Classe de Modificadores. ? qui que coloco todos os programinhas individuais que costumo usar com 
    frequencia, mas que n?o se encaixam nas outras classes
    '''
    def __init__(self) -> None:
        pass
    @classmethod
    def GetTimeAgora():
            agora = datetime.now() 
            return agora.strftime("%H:%M:%S")
    
    @classmethod
    def ModSTR(cls, Item: str, Teste: str = " ", Mudar_para: str = ""):
        '''
        Metodo para sustituir ou limpar itens de uma string.
        Ele vai testar se o item est? la e se estiver ele vai substiu?-lo 
        
        '''
        if Teste in Item:
            Item = Item.replace(Teste, Mudar_para)
        return Item

class Notes:
    
    def __init__(self) -> None:
        pass
    @classmethod
    def BuscaDataTransfer(cls, Numero_RC: str):
        cnxn = pyodbc.connect('DSN=TRANSFER', autocommit=True, readonly=True) # Criando uma conexao e Armazenando numa variavel. ESTUDAR O CONECT E OS PARaMETROS DO PYODBC
        Numero_RC = Mod.ModSTR(Numero_RC,"\n", "")
        Rc = f"'%{Numero_RC}'"
        sql = f' SELECT RequisicaoCompra, _24 FROM "_SGL_Tabela_de_Contratos_" WHERE "RequisicaoCompra" LIKE {Rc}'
        df_classe = pd.read_sql(sql,cnxn)
        # Carregando os dados do DataFrame para a planilha do Excel
        for row in dataframe_to_rows(df_classe, index=False, header=True):
            if Numero_RC in row[0]:
                Data = row[1]
                Data = Data.split(" ")[0]
                ano, mes, dia = Data.split("-")
                Data = f"{dia}.{mes}.{ano}"
                break
            
        if Data:
            return Data
        else:
            ModDir.Mensagem("Erro ao loscalizar data da RC")

class RECT(ctypes.Structure):
    _fields_ = [("left", wintypes.LONG),
                ("top", wintypes.LONG),
                ("right", wintypes.LONG),
                ("bottom", wintypes.LONG)]