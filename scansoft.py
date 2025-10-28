import os

import sys

from pylablib.devices import HighFinesse

import time

import matplotlib.pyplot as plt

import matplotlib.colorbar

import time

import nidaqmx

from nidaqmx.constants import Edge, CountDirection

import tkinter

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk

from matplotlib.figure import Figure

import matplotlib.animation as animation

import numpy as np

import tkinter as tk



from datetime import date

from serial import Serial

from struct import unpack

from numpy import mean

import pdb

import pandas as pd

import seaborn as sns

import subprocess

import threading

from pylablib.devices import PhysikInstrumente

from datetime import datetime, timedelta

import json

from scipy.ndimage import maximum_filter

from scipy.ndimage import generate_binary_structure, binary_erosion

from matplotlib.patches import Circle

from scipy.spatial.distance import cdist

from scipy.ndimage import label

from scipy.signal import argrelextrema

import scipy.optimize

import pyautogui

import pygetwindow as gw



import sys

from PyQt5 import QtWidgets

from PyQt5.QtWidgets import QApplication, QWidget, QVBoxLayout, QPushButton, QLabel, QLineEdit, QGridLayout, QCheckBox, QComboBox

from PyQt5.QtCore import QTimer, QThread, pyqtSignal,QEvent

from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas

from PyQt5.QtGui import QStandardItemModel, QStandardItem

from PyQt5.QtCore import Qt, QPoint

import random

import logging

import pyvisa

from ctypes import *

from nidaqmx.constants import AcquisitionType

from sklearn.preprocessing import MinMaxScaler

import win32gui

import win32com.client

import traceback





"""

改善すべきところ

1リアルタイムのグラフの待ち時間問題

光子数、波長のグラフの更新はxmsごとに読み取りを行うが、光子数はxms待ってカウントを行う。同時並行ではないので実際に更新されるのは2xmsごと。失われているデータもありそう。

wavelength meterはたまに0を返す。この際に今は基本的に無視をしているがそれでいいのか?

"""

#リストの定義

wavelength_list=[]

wavelength_list_ani=[]

photoncounts_list=[]

photoncounts_list_ani=[]

frame_list=[]

power_list=[]

voltage_list=[]

time_list=[]

class CheckableComboBox(QComboBox):

    def __init__(self, parent=None):

        super(CheckableComboBox, self).__init__(parent)

        self.setModel(QStandardItemModel(self))



    def addItem(self, text, checkable=True, checked=False):

        item = QStandardItem(text)

        if checkable:

            item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)

            item.setData(Qt.Checked if checked else Qt.Unchecked, Qt.CheckStateRole)

        self.model().appendRow(item)



    def item_checked(self, index):

        item = self.model().item(index)

        return item.checkState() == Qt.Checked



    def checked_items(self):

        checked_items = []

        for index in range(self.count()):

            if self.item_checked(index):

                checked_items.append(float(self.model().item(index).text()))

        return checked_items

#wavelengthmeterの設定





class OptimizationThread(QThread):

    data_updated = pyqtSignal(list)

    stop_thread = False

    

    def run(self):

        self.rm, self.inst = PIdev_connect()

        while not self.stop_thread:

            x_opt_list=[]

            photoncounts_x_opt_list=[]

            y_opt_list=[]

            photoncounts_y_opt_list=[]

            z_opt_list=[]

            photoncounts_z_opt_list=[]

            with nidaqmx.Task() as ci_task:

            

                #光子数を読み込むためのカウント

                #光子数を読み込むためのカウント

                ci_task.ci_channels.add_ci_count_edges_chan(

                "Dev1/ctr1",

                edge=Edge.RISING,

                initial_count=0,

                count_direction=CountDirection.COUNT_UP

                )

                ci_task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7"

                #現在の位置を取得

                x_cur=float(self.inst.query("1TP"))

                for x in np.arange( x_cur-0.5,x_cur+0.5, 0.05):

                    mv1_cmd = '1ma'+str(x)

                    self.inst.write(mv1_cmd)

                    ci_task.start()

                    initial_count = ci_task.read()

                    # scaninttime分待つ

                    time.sleep(0.5)

                    # scaninttime_ms後のカウンタ値を読み取り

                    final_count = ci_task.read()

                    ci_task.stop()

                    photoncounts=final_count-initial_count

                    x_opt_list.append(x)

                    photoncounts_x_opt_list.append(photoncounts)

                x_opt=self.gaussian_fit(x_opt_list,photoncounts_x_opt_list,x_cur)

                mv1_cmd = '1ma'+str(x_opt)

                self.inst.write(mv1_cmd)

                

                y_cur=float(self.inst.query("2TP"))

                for y in np.arange( y_cur-0.5,y_cur+0.5, 0.05):

                    mv2_cmd = '2ma'+str(y)

                    self.inst.write(mv2_cmd)

                    ci_task.start()

                    initial_count = ci_task.read()

                    # scaninttime分待つ

                    time.sleep(0.5)

                    # scaninttime_ms後のカウンタ値を読み取り

                    final_count = ci_task.read()

                    ci_task.stop()

                    photoncounts=final_count-initial_count

                    y_opt_list.append(y)

                    photoncounts_y_opt_list.append(photoncounts)

                y_opt=self.gaussian_fit(y_opt_list,photoncounts_y_opt_list,y_cur)

                mv2_cmd = '2ma'+str(y_opt)

                self.inst.write(mv2_cmd)

                

                z_cur=float(self.inst.query("3TP"))

                for z in np.arange( z_cur-1,z_cur+1, 0.05):

                    mv3_cmd = '3ma'+str(z)

                    self.inst.write(mv3_cmd)

                    ci_task.start()

                    initial_count = ci_task.read()

                    # scaninttime分待つ

                    time.sleep(0.5)

                    # scaninttime_ms後のカウンタ値を読み取り

                    final_count = ci_task.read()

                    ci_task.stop()

                    photoncounts=final_count-initial_count

                    z_opt_list.append(z)

                    photoncounts_z_opt_list.append(photoncounts)

                z_opt=self.gaussian_fit(z_opt_list,photoncounts_z_opt_list,z_cur)

                mv3_cmd = '3ma'+str(z_opt)

                self.inst.write(mv3_cmd)

                time.sleep(0.5)  # 処理の例



    def gaussian_fit(self,x_list,y_list,start):

        def gauss(x,xmax,sigma):

            a=max(y_list)

            return a*np.exp(-(x - xmax)**2 / (2*sigma**2))

    

        para_ini=[start,0.3]

        try:

            para_opt, cov = scipy.optimize.curve_fit(gauss, x_list, y_list, para_ini)

            print(para_opt[0])

            if para_opt[0]<start+2 and para_opt[0]>start-2:

                return para_opt[0]

            else:

                # y_listの最大値のインデックスを取得

                max_y_index = y_list.index(max(y_list))

                # 対応するx_listの値を返す

                return x_list[max_y_index]

        except:

            print("fail_optimization><")

            # y_listの最大値のインデックスを取得

            max_y_index = y_list.index(max(y_list))

            # 対応するx_listの値を返す

            return x_list[max_y_index]

    



    def stop(self):

        self.stop_thread = True









#波長、光子数をtxtファイルに書き込む関数

def write_list_to_file(offset,listA,listB):

    today = date.today()

    date_str = today.strftime('%Y-%m-%d')

    os.makedirs(date_str, exist_ok=True)

    filename=f"{offset}"

    file_path = os.path.join(date_str,filename)

    with open(file_path+".txt", 'w') as file:

        for a,b in zip(listA, listB):

            file.write(f"{a}\t{b}\n")



#3津のリストをtxtファイルに書き込む関数

def write_list_to_file3(offset,listA,listB):

    today = date.today()

    date_str = today.strftime('%Y-%m-%d')

    os.makedirs(date_str, exist_ok=True)

    filename=f"{offset}"

    file_path = os.path.join(date_str,filename)

    with open(file_path+".txt", 'w') as file:

        for a,b in zip(listA, listB):

            file.write(f"{a}\t{b}\n")





class UpdateFigureThread(QThread):

    data_updated = pyqtSignal(list)

    stop_thread = False

    sleep_time = 10



    def run(self):

        with nidaqmx.Task() as task:

            try:

                task.ci_channels.add_ci_count_edges_chan(

                    "Dev1/ctr1",

                    edge=Edge.RISING,

                    initial_count=0,

                    count_direction=CountDirection.COUNT_UP

                )

                task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7"

                task.start()



                while not self.stop_thread:

                    initial_count = task.read()

                    time.sleep(self.sleep_time / 1000)

                    final_count = task.read()

                    count_during_10ms = final_count - initial_count

                    self.data_updated.emit([count_during_10ms])

            except:

                print("cannot start")

            

    



    def stop(self):

        self.stop_thread = True

        self.wait()





"""class UpdateFigureThread(QThread):

    data_updated = pyqtSignal(list)

    stop_thread = False

    sleep_time = 10

    def run(self):

        

        with nidaqmx.Task() as task:

            #task.ci_channels.add_ci_count_edges_chan("Dev1/ctr1")

            # カウンタ入力チャンネルを追加し、PFI0を物理入力として指定

            task.ci_channels.add_ci_count_edges_chan(

                "Dev1/ctr1",

                edge=Edge.RISING,

                initial_count=0,

                count_direction=CountDirection.COUNT_UP

            )



            # PFI0端子の物理入力を指定

            task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7"

            task.start()

            while not self.stop_thread:

                

                initial_count = task.read()

                time.sleep(self.sleep_time/1000)

                final_count = task.read()

                

                count_during_10ms = final_count - initial_count

                self.data_updated.emit([count_during_10ms])

                #print(f'Count during 100ms: {count_during_10ms}')

                #time.sleep(0.01)

            



    def stop(self):

        with nidaqmx.Task() as task:

            task.stop()

        self.stop_thread = True"""



def PIdev_connect():

    # インスタンス生成、おまじないのようなもの

    rm = pyvisa.ResourceManager()

    # PCに接続された計測器のVISAリソース名の取得

    visa_list = rm.list_resources()

    # VISAリソース名

    gpib = visa_list[1] #GPIB入力を指定

    # 計測器の指定

    inst = rm.open_resource(gpib)

    ###クエリ'GI' は計測器の機種情報を聞く

    print(inst.query("GI"))

    inst.write('1SL1')

    inst.write('2SL1')

    inst.write('3SL1')

    return rm,inst #指定した計測器を返す



def PIdev_disconnect(rm):

    rm.close



class ExampleWidget(QWidget):

    def __init__(self):

        super().__init__()

        self.initUI()

        self.spe=106

        self.pol=1

        self.rm, self.inst = PIdev_connect()

        self.is_running = False  # 最適化ループボタンの状態を管理するフラグ



    def event(self, event):

        if event.type() == QEvent.WindowActivate:

            # ウィンドウがアクティブになった場合にスレッドを再開

            if not self.update_figure_thread.isRunning():

                

                # リアルタイム更新を再開

                self.update_figure_thread = UpdateFigureThread()

                self.update_figure_thread.data_updated.connect(self.update_figure)

                self.update_figure_thread.start()



        elif event.type() == QEvent.WindowDeactivate:

            # ウィンドウが非アクティブになった場合にスレッドを停止

            if self.update_figure_thread.isRunning():

                self.update_figure_thread.stop()

                self.update_figure_thread.wait()

        return super().event(event)



    def initUI(self):

        self.figure = Figure()

        self.canvas = FigureCanvas(self.figure)

        self.axis = self.figure.add_subplot(111)

        self.data = [random.random() for _ in range(300)]



        self.figure2 = Figure()

        self.canvas2 = FigureCanvas(self.figure2)

        self.axis2 = self.figure2.add_subplot(111)

        self.canvas2.mpl_connect('button_press_event', self.move_to)

        self.marker, = self.axis2.plot([], [], 'ro')  # 初期状態のマーカ

        self.current_marker=None



        self.figure3 = Figure()

        self.canvas3 = FigureCanvas(self.figure3)

        self.axis3 = self.figure3.add_subplot(131)

        self.axis4= self.figure3.add_subplot(132)

        self.axis5= self.figure3.add_subplot(133)





        self.resize(2000, 1000)

        self.move(300, 300)

        self.setWindowTitle('scansoft')



        #self.axis.plot(self.data, 'r-')

        #self.axis.set_ylim(0, 1)





        #共焦点パラメータ設定 

              

        self.textbox_center_x = QLineEdit()

        self.textbox_center_x.setText('50')

        self.label_center_x = QLabel('x center')

        self.textbox_center_y = QLineEdit()

        self.textbox_center_y.setText('50')

        self.label_center_y = QLabel('y center')

        self.textbox_x_span = QLineEdit()

        self.textbox_x_span.setText('10')

        self.label_x_span = QLabel('x span')

        self.textbox_y_span = QLineEdit()

        self.textbox_y_span.setText('10')

        self.label_y_span = QLabel('y span')

        self.textbox_scanstep = QLineEdit()

        self.textbox_scanstep.setText('0.2')

        self.label_scanstep = QLabel('scan step')

        self.textbox_scaninttime = QLineEdit()

        self.textbox_scaninttime.setText('50')

        self.label_scaninttime= QLabel('scan int time')

        self.textbox_samplename = QLineEdit()

        self.label_samplename= QLabel('samplename')



        #十字ボタンの作成

        self.move_up_button = QPushButton('↑',self)

        self.move_up_button.clicked.connect(self.move_up_thre)

        self.move_down_button = QPushButton('↓',self)

        self.move_down_button.clicked.connect(self.move_down_thre)

        self.move_right_button = QPushButton('→',self)

        self.move_right_button.clicked.connect(self.move_right_thre)

        self.move_left_button = QPushButton('←',self)

        self.move_left_button.clicked.connect(self.move_left_thre)

        self.move_near_button = QPushButton('↑↑',self)

        self.move_near_button.clicked.connect(self.move_near_thre)

        self.move_away_button = QPushButton('↓↓',self)

        self.move_away_button.clicked.connect(self.move_away_thre)

        self.move_z_center_button = QPushButton('〇',self)

        self.move_z_center_button.clicked.connect(self.move_zcenter)

        self.textbox_movestep=QLineEdit()

        self.textbox_movestep.setText("0.1")

        self.label_movestep=QLabel("move step(um)")

        #self.button = QPushButton('Clear!!')

        #self.label = QLabel('connected')

        #self.button.clicked.connect(self.label.clear)



        #自動測定設定

        self.textbox_x_start = QLineEdit()

        self.textbox_x_start.setText('20')

        self.label_x_start = QLabel('x start')

        self.textbox_x_end = QLineEdit()

        self.textbox_x_end.setText('80')

        self.label_x_end = QLabel('x end')

        self.textbox_y_start = QLineEdit()

        self.textbox_y_start.setText('20')

        self.label_y_start = QLabel('y start')

        self.textbox_y_end = QLineEdit()

        self.textbox_y_end.setText('80')

        self.label_y_end = QLabel('y end')

        self.textbox_ratio = QLineEdit()

        self.textbox_ratio.setText('7')

        self.label_ratio = QLabel('ratio')

        self.textbox_threshhold = QLineEdit()

        self.textbox_threshhold.setText('500')

        self.label_threshhold = QLabel('Threshhold')

        self.automation_button = QPushButton('automation')

        self.automation_button.clicked.connect(self.auto_measurement)

        self.checkbox=QCheckBox("54?")

        self.checkbox.stateChanged.connect(self.changeremote)

        #spectrum設定

        self.textbox_spe_time = QLineEdit()

        self.textbox_spe_time.setText('180')

        self.label_spe_time = QLabel('spectrum time')

        self.acq_spe_button = QPushButton('acq_spectrum')

        self.acq_spe_button.clicked.connect(self.acq_spectrum)       

        self.flip_button = QPushButton('flip')

        self.flip_button.clicked.connect(self.flip)



        #共焦点ボタン

        self.heatmap_button = QPushButton('confocal scan')

        self.heatmap_button.clicked.connect(self.show_heatmap_real_time)



        self.optimize_button = QPushButton('optimize')

        self.optimize_button.clicked.connect(self.optimize)

        self.cancel_button = QPushButton('cancel')

        self.cancel_button.clicked.connect(self.stop_process)

        

        self.start_stop_button = QPushButton("Opt_Start", self)

        self.start_stop_button.clicked.connect(self.toggle_optimization)

        #self.realtime_confocal_button = QPushButton('realtime scan')

        #self.realtime_confocal_button.clicked.connect(self.show_heatmap_real_time)

        #AOMの操作のボタン

        self.is_on = False

        self.toggle_button = QtWidgets.QPushButton('AOM', self)

        self.toggle_button.clicked.connect(self.toggle_voltage)



        #光子数の保存

        self.textbox_acmtime = QLineEdit(self)

        self.textbox_acmtime.setText('10')

        self.textbox_acmtime.setPlaceholderText('Enter sleep time (seconds)')

        self.textbox_acmtime.returnPressed.connect(self.update_sleep_time)



        self.label_totaltime = QLabel('光子数測定の全体時間')

        self.textbox_total_time=QLineEdit()

        self.textbox_total_time.setText('50')

        self.photoncounts_button = QPushButton('save photoncounts')

        self.photoncounts_button.clicked.connect(self.intensity_timetrace)

        self.label_exc_power = QLabel('励起強度(uW)')

        self.textbox_exc_power=QLineEdit()

        self.textbox_exc_power.setText('500')



        #偏光依存性の測定

        self.label_anglestep = QLabel('角度ステップ')

        self.textbox_anglestep=QLineEdit()

        self.textbox_anglestep.setText('30')

        self.checkbox_pol=QCheckBox("only counts?")

        self.checkbox_pol.stateChanged.connect(self.changepolset)

        self.poldep_button = QPushButton('偏光依存測定')

        self.poldep_button.clicked.connect(self.pol_dep)



        

        #強度依存性の測定

        self.powdep_button = QPushButton('強度依存測定')

        self.powdep_button.clicked.connect(self.pow_dep_spe)

        self.powdep_button = QPushButton('強度指定')

        self.powdep_button.clicked.connect(self.flip_powermeter)

        #測定する強度の指定

        # コンボボックスの幅を設定

        

        self.combo = CheckableComboBox(self)

        self.combo.setFixedWidth(100)

        self.combo.addItem("0.01",checked=False)

        self.combo.addItem("0.02",checked=False)

        self.combo.addItem("0.05",checked=False)

        self.combo.addItem("0.1",checked=False)

        self.combo.addItem("0.2",checked=False)

        self.combo.addItem("0.5",checked=False)

        self.combo.addItem("1",checked=True)

        self.combo.addItem("2",checked=True)

        self.combo.addItem("5",checked=True)

        self.combo.addItem('10',checked=True)

        self.combo.addItem('20',checked=True)

        self.combo.addItem("50",checked=True)

        self.combo.addItem("100",checked=True)

        self.combo.addItem("200",checked=True)

        self.combo.addItem("500",checked=False)

        self.combo.addItem("1000",checked=False)

        self.combo.addItem("2000",checked=False)

        self.combo.addItem("5000",checked=False)

        self.combo.addItem("10000",checked=False)

        self.combo.addItem("20000",checked=False)

    



        # コンボボックスの作成波長選択

        self.label_wavelength = QLabel('励起波長')

        self.combo_wavelength = QComboBox(self)

        self.combo_wavelength.addItem("532nm")

        self.combo_wavelength.addItem("740nm")

        self.combo_wavelength.addItem("685nm")

        self.combo_wavelength.addItem("other")

        self.textbox_wavelength=QLineEdit()





        #textboxの設置

        self.grid = QGridLayout()

        #self.grid.addWidget(self.button, 0, 0, 1, 1)

        #self.grid.addWidget(self.label, 1, 0, 1, 1)

        self.grid.addWidget(self.canvas, 2, 0, 1, 10)

        self.grid.addWidget(self.textbox_center_x, 7, 21, 1, 1)

        self.grid.addWidget(self.label_center_x, 7, 20, 1, 1)

        self.grid.addWidget(self.textbox_center_y, 7, 23, 1, 1)

        self.grid.addWidget(self.label_center_y, 7, 22, 1, 1)

        self.grid.addWidget(self.textbox_x_span, 8, 21, 1, 1)

        self.grid.addWidget(self.label_x_span, 8, 20, 1, 1)

        self.grid.addWidget(self.textbox_y_span, 8, 23, 1, 1)

        self.grid.addWidget(self.label_y_span, 8, 22, 1, 1)

        self.grid.addWidget(self.textbox_scanstep, 9, 21, 1, 1)

        self.grid.addWidget(self.label_scanstep, 9, 20, 1, 1)

        self.grid.addWidget(self.textbox_scaninttime, 9, 23, 1, 1)

        self.grid.addWidget(self.label_scaninttime, 9, 22, 1, 1)

        self.grid.addWidget(self.textbox_samplename, 0, 21, 1, 1)

        self.grid.addWidget(self.label_samplename, 0, 20, 1, 1)

        #共焦点ボタン

        self.grid.addWidget(self.heatmap_button, 6, 20, 1, 1)



        self.grid.addWidget(self.cancel_button, 6, 22, 1, 1)

        self.grid.addWidget(self.optimize_button, 6, 23, 1, 1)

        self.grid.addWidget(self.start_stop_button, 6, 24, 1, 1)

        self.grid.addWidget(self.canvas2, 1, 20, 5, 10)

        self.grid.addWidget(self.canvas3, 11, 20, 5, 10)



        #十字ボタン

        self.grid.addWidget(self.move_up_button,7,25,1,1)

        self.grid.addWidget(self.move_down_button,9,25,1,1)

        self.grid.addWidget(self.move_left_button,8,24,1,1)

        self.grid.addWidget(self.move_right_button,8,26,1,1)

        self.grid.addWidget(self.move_near_button,7,27,1,1)

        self.grid.addWidget(self.move_z_center_button,8,27,1,1)

        self.grid.addWidget(self.move_away_button,9,27,1,1)

        self.grid.addWidget(self.label_movestep,10,24,1,1)

        self.grid.addWidget(self.textbox_movestep,10,25,1,1)

        #自動測定関連

        self.grid.addWidget(self.label_x_start,4,6,1,1)

        self.grid.addWidget(self.textbox_x_start,4,7,1,1)

        self.grid.addWidget(self.label_x_end,4,8,1,1)

        self.grid.addWidget(self.textbox_x_end,4,9,1,1)

        self.grid.addWidget(self.label_y_start,5,6,1,1)

        self.grid.addWidget(self.textbox_y_start,5,7,1,1)

        self.grid.addWidget(self.label_y_end,5,8,1,1)

        self.grid.addWidget(self.textbox_y_end,5,9,1,1)

        self.grid.addWidget(self.label_ratio,6,6,1,1)

        self.grid.addWidget(self.textbox_ratio,6,7,1,1)

        self.grid.addWidget(self.label_threshhold,6,8,1,1)

        self.grid.addWidget(self.textbox_threshhold,6,9,1,1)

        self.grid.addWidget(self.automation_button,7,9,1,1)

        self.grid.addWidget(self.checkbox,7,8,1,1)

        #スペクトルボタン

        self.grid.addWidget(self.label_spe_time,8,6,1,1)

        self.grid.addWidget(self.textbox_spe_time,8,7,1,1)

        self.grid.addWidget(self.acq_spe_button,8,8,1,1)

        self.grid.addWidget(self.flip_button,9,8,1,1)

        self.setLayout(self.grid)



        #光子数を保存する

        self.grid.addWidget(self.textbox_acmtime, 7, 0, 1, 2)

        self.grid.addWidget(self.label_totaltime, 8, 0, 1, 1)

        self.grid.addWidget(self.textbox_total_time, 8, 1, 1, 1)

        self.grid.addWidget(self.label_exc_power, 8, 2, 1, 1)

        self.grid.addWidget(self.textbox_exc_power, 8, 3, 1, 1)

        self.grid.addWidget(self.photoncounts_button, 8, 4, 1, 1)

        #変更依存性

        self.grid.addWidget(self.label_anglestep, 9, 0, 1, 1)

        self.grid.addWidget(self.textbox_anglestep, 9, 1, 1, 1)

        self.grid.addWidget(self.checkbox_pol, 9, 2, 1, 1)

        self.grid.addWidget(self.poldep_button, 9, 3, 1, 1)

        #self.grid.addWidget(self.photoncounts_button, 8, 4, 1, 1)



        #強度依存性

        self.grid.addWidget(self.label_wavelength,10,0,1,1)

        self.grid.addWidget(self.powdep_button, 10, 3, 1, 1)

        self.grid.addWidget(self.powdep_button, 10, 4, 1, 1)

        self.grid.addWidget(self.combo_wavelength,10,1,1,1)

        self.grid.addWidget(self.textbox_wavelength,10,2,1,1)

        self.grid.addWidget(self.combo,10,5,5,1)

        self.show()

        self.optimization_thread=OptimizationThread()

        self.update_figure_thread = UpdateFigureThread()

        self.line, = self.axis.plot(self.data, 'r-')

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()





    def update_sleep_time(self):

        sleep_time = float(self.textbox_acmtime.text())

        self.update_figure_thread.sleep_time = sleep_time

        self.stop_thread()

        self.start_thread()



    def start_thread(self):

        self.update_figure_thread.stop_thread = False

        self.update_figure_thread.start()



    def stop_thread(self):

        self.update_figure_thread.stop()

        self.update_figure_thread.wait()



    def changeremote(self, state):

        if state==2:

            self.spe=54

        else:

            self.spe=106

    

    def move_up_thre(self):

        # リアルタイム更新を停止

        self.update_figure_thread.stop()

    

        self.update_figure_thread.wait()

        movestep = float(self.textbox_movestep.text())

        mv2_cmd = '2mr' + str(movestep)

        self.inst.write(mv2_cmd) # At 2 axis, Move to Relative value = movestep

        # stage1.close()

        #現在のマーカーの位置の取得

        x,y=self.current_marker.get_data()

        y_new=y+movestep

        self.current_marker.remove()

        self.current_marker,=self.current_marker,=self.axis2.plot(x,y_new,"bo",markersize=5,zorder=5)

        self.canvas2.draw()

        # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()

        



    def move_down_thre(self):

        # リアルタイム更新を停止

        self.update_figure_thread.stop()

    

        self.update_figure_thread.wait()

        movestep = -float(self.textbox_movestep.text())

        mv2_cmd = '2mr'+str(movestep)

        self.inst.write(mv2_cmd) # At 2 axis, Move to Relative value = movestep

        # stage1.close()

        #現在のマーカーの位置の取得

        x,y=self.current_marker.get_data()

        y_new=y+movestep

        self.current_marker.remove()

        self.current_marker,=self.current_marker,=self.axis2.plot(x,y_new,"bo",markersize=5,zorder=5)

        self.canvas2.draw()

        # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()



    def move_right_thre(self):

        # リアルタイム更新を停止

        self.update_figure_thread.stop()

    

        self.update_figure_thread.wait()

        movestep = float(self.textbox_movestep.text())

        mv1_cmd = '1mr' + str(movestep)

        self.inst.write(mv1_cmd) # At 1 axis, Move to Relative value = movestep

        # stage1.close()

        #現在のマーカーの位置の取得

        x,y=self.current_marker.get_data()

        x_new=x+movestep

        self.current_marker.remove()

        self.current_marker,=self.current_marker,=self.axis2.plot(x_new,y,"bo",markersize=5,zorder=5)

        self.canvas2.draw()

        # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()



    def move_left_thre(self):

        # リアルタイム更新を停止

        self.update_figure_thread.stop()

    

        self.update_figure_thread.wait()



        movestep = -float(self.textbox_movestep.text())

        mv1_cmd = '1mr' + str(movestep)

        self.inst.write(mv1_cmd) # At 1 axis, Move to Relative value = movestep

        # stage1.close()

        #現在のマーカーの位置の取得

        x,y=self.current_marker.get_data()

        x_new=x+movestep

        self.current_marker.remove()

        self.current_marker,=self.current_marker,=self.axis2.plot(x_new,y,"bo",markersize=5,zorder=5)

        self.canvas2.draw()

        # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()



    def move_near_thre(self):

        # リアルタイム更新を停止

        self.update_figure_thread.stop()

    

        self.update_figure_thread.wait()

        movestep = -float(self.textbox_movestep.text())

        mv3_cmd = '3mr' + str(movestep)

        self.inst.write(mv3_cmd) # At 3 axis, Move to Relative value = movestep

        # stage1.close()

        # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()



    def move_away_thre(self):

        # リアルタイム更新を停止

        self.update_figure_thread.stop()

    

        self.update_figure_thread.wait()

        movestep=float(self.textbox_movestep.text())

        mv3_cmd = '3mr'+str(movestep)

        self.inst.write(mv3_cmd) # At 1 axis, Move to Relative value = movestep

        # stage1.close()

        # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()



    def move_zcenter(self):

        mv3_cmd = '3ma'+str(5)

        self.inst.write(mv3_cmd) # At 1 axis, Move to Relative value = movestep



    def on_click(self, event):

        if event.inaxes == self.axis2:

            x = event.xdata

            y = event.ydata

            print(f"Clicked at: ({x}, {y}) in data coordinates")

        return x,y



    def acquire_currentpos(self):

        stage1 = PhysikInstrumente.PIE516("COM4")

        pos=stage1.get_position()

        print(pos)

        stage1.close()



    def move_to(self,event):

    

        x,y=self.on_click(event)

        

        # リアルタイム更新を停止

        self.update_figure_thread.stop()

        self.update_figure_thread.wait()

 

        if event.inaxes is not None:

            #piezo controllerに接続

            mv1_cmd = '1ma'+str(x)

            self.inst.write(mv1_cmd) # At 1 axis, Move to Absolute value = x

            mv2_cmd = '2ma'+str(y)

            self.inst.write(mv2_cmd) # At 2 axis, Move to Absolute value = y

            # stage1.close()



            if self.current_marker in self.axis2.get_lines():

                self.current_marker.remove()





            # クリック位置にマーカを表示

            self.marker.set_data([x], [y])

            self.current_marker,=self.axis2.plot(x,y,"bo",markersize=5,zorder=5)

            self.canvas2.draw()



            # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()



    def update_figure(self, new_data):



        if len(new_data) > 1:

            new_data = [new_data[-1]]



        self.data = self.data[1:] + new_data

        #print(self.data)

        if len(self.data) > 300:

            self.data.pop(0)

        #self.axis.cla()

        #self.axis.plot(self.data, 'r-')

        self.line.set_ydata(self.data)

        

        self.axis.relim()

        self.axis.autoscale_view()

        self.canvas.draw()

    

    #リアルタイムに共焦点像を表示

    def show_heatmap_real_time(self):

        if self.current_marker is not None:

            try:

                self.current_marker.remove()

            except:

                print("マーカーがないよ")



        self.stop_flag=False

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()









        # テキストボックスから値を取得

        center_x = float(self.textbox_center_x.text())

        center_y = float(self.textbox_center_y.text())

        x_span = float(self.textbox_x_span.text())

        y_span = float(self.textbox_y_span.text())

        scanstep = float(self.textbox_scanstep.text())

        scaninttime = float(self.textbox_scaninttime.text())



        # confocal関数を呼び出してデータを取得

        #data = confocal(center_x, center_y, x_span, y_span, scanstep, scaninttime)





        data = {'x': [], 'y': [], 'photon_counts': []}

        with nidaqmx.Task() as ci_task:

            #入力されたscanのパラメータを電圧値に変換(1V=10um)

            #x,yの範囲を指定

            x_start=center_x-x_span/2

            x_end=center_x+x_span/2

            y_start=center_y-y_span/2

            y_end=center_y+y_span/2

            #scaninttimeをmsからsに変換

            scaninttime_ms=scaninttime/1000

            #光子数を読み込むためのカウント

            ci_task.ci_channels.add_ci_count_edges_chan(

                "Dev1/ctr1",

                edge=Edge.RISING,

                initial_count=0,

                count_direction=CountDirection.COUNT_UP

            )

            #rm,inst=PIdev_connect()

            # PFI0端子の物理入力を指定

            ci_task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7"

            ci_task.start()

            #piezo controllerに接続

            #stage1 = PhysikInstrumente.PIE516("COM4")

            #xyの初期値に移動する

            

            mv1_cmd = '1MA'+str(x_start)

            

            self.inst.write(mv1_cmd) # At 1 axis, Move to Absolute value = x

            

            time.sleep(0.01)

            mv2_cmd = '2MA'+str(y_start)

            self.inst.write(mv2_cmd) # At 1 axis, Move to Absolute value = y

            

            y=y_start

            x=x_start

            #y_end_volに到達するまでループを回す

            # Loop until the voltage of ao2 reaches the final voltage

            

            """# Increase the voltage of x from start to end

            initial_count = ci_task.read()

            # scaninttime分待つ

            time.sleep(scaninttime_ms)

            # scaninttime_ms後のカウンタ値を読み取り

            final_count = ci_task.read()

            

            

            

            photon_counts=final_count-initial_count

            # データを更新します

            data['x'].append(x)

            data['y'].append(y)

            data['photon_counts'].append(photon_counts)



            

            x_list = np.array(data['x'])

            y_list = np.array(data['y'])

            photon_counts = np.array(data['photon_counts'],dtype=float)

            heatmap, xedges, yedges = np.histogram2d(x_list, y_list, bins=(len(set(x_list)), len(set(y_list))),weights=photon_counts)

            extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]

            



            self.axis2.cla()

            self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot')

            self.canvas2.draw()

            QtWidgets.QApplication.processEvents()  # GUIの更新を強"""





            while y <= y_end and not self.stop_flag:



                

                for x in np.arange(x_start, x_end+0.01, scanstep):

                    if self.stop_flag:

                        break



                    

                    #starttime=time.time()

                    x=round(x,1)

                    #move_toを使うとposition取得まで行うため時間がかかりすぎるので中身直接読みだした

                    #stage1._ensure_single_axis("B")

                    mv1_cmd = '1ma'+str(x)

                    self.inst.write(mv1_cmd) # At 1 axis, Move to Absolute value = x

                    #stage1.move_to(x,"B")

                    print(self.inst.query("1TP"))

                    #光子数を読み取る

                

                    initial_count = ci_task.read()

                    # scaninttime分待つ

                    time.sleep(scaninttime_ms)

                    # scaninttime_ms後のカウンタ値を読み取り

                    final_count = ci_task.read()

                                                                    

                    photon_counts=final_count-initial_count

                    # データを更新します

                    data['x'].append(x)

                    data['y'].append(y)

                    data['photon_counts'].append(photon_counts)

                    

                    

                    x_list = np.array(data['x'])

                    y_list = np.array(data['y'])

                    photon_counts = np.array(data['photon_counts'],dtype=float)

                    



                    heatmap, xedges, yedges = np.histogram2d(x_list, y_list, bins=(len(set(x_list)), len(set(y_list))),weights=photon_counts)

                    extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]

                    

                    self.axis2.cla()

                    self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot')

                    self.canvas2.draw()

                    QtWidgets.QApplication.processEvents()  # GUIの更新を強制



                    #endttime=time.time()

                    #print(endttime-starttime)

                              

                #y_volを上げる

                y=y+scanstep

                y=round(y,1)

                #stage1._ensure_single_axis("C")

                mv2_cmd = '2ma'+str(y)

                self.inst.write(mv2_cmd) # At 1 axis, Move to Absolute value = x

                 

                                    

                # Decrease the voltage of x from end to start

                for x in np.arange( x_end,x_start-0.01, -scanstep):

                    if self.stop_flag:

                        break

                    #stage1._ensure_single_axis("B")

                    mv1_cmd = '1ma'+str(x)

                    self.inst.write(mv1_cmd) # At 1 axis, Move to Absolute value = x

                    x=round(x,1)

                    #光子数を読み取る

                    #ci_task.start()

                    initial_count = ci_task.read()

                    # scaninttime分待つ

                    time.sleep(scaninttime_ms)

                    # scaninttime_ms後のカウンタ値を読み取り

                    final_count = ci_task.read()

                    #ci_task.stop()

                    photon_counts=final_count-initial_count

                    # データを更新します

                    data['x'].append(x)

                    data['y'].append(y)

                    data['photon_counts'].append(photon_counts)



                    

                    x_list = np.array(data['x'])

                    y_list = np.array(data['y'])

                    photon_counts = np.array(data['photon_counts'],dtype=float)

                    

                    heatmap, xedges, yedges = np.histogram2d(x_list, y_list, bins=(len(set(x_list)), len(set(y_list))),weights=photon_counts)

                    extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]

                    

                    self.axis2.cla()

                    self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot') 

                    self.canvas2.draw()

                    QtWidgets.QApplication.processEvents()  # GUIの更新を強制

                 

                # Increase the voltage of ao2 by step size

                y=y+scanstep

                y=round(y,1)

                #stage1._ensure_single_axis("C")

                mv2_cmd = '2ma'+str(y)

                self.inst.write(mv2_cmd) # At 1 axis, Move to Absolute value = x

                

                





           

            ci_task.stop()



        # ヒートマップを生成

        x = np.array(data['x'])

        y = np.array(data['y'])

        photon_counts = np.array(data['photon_counts'])

        heatmap, xedges, yedges = np.histogram2d(x, y, bins=(len(set(x)), len(set(y))), weights=photon_counts)

        extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]



        self.axis2.cla()

        self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot')

        self.canvas2.draw()



        self.save_confocal(center_x,center_y,data)



        # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()



    #リアルタイムに共焦点像を表示(きれい)

   

    def show_heatmap_real_time_auto(self,center_x,center_y):

        self.stop_flag=False





        # テキストボックスから値を取得

        x_span = float(self.textbox_x_span.text())

        y_span = float(self.textbox_y_span.text())

        scanstep = float(self.textbox_scanstep.text())

        scaninttime = float(self.textbox_scaninttime.text())



        # confocal関数を呼び出してデータを取得

        #data = confocal(center_x, center_y, x_span, y_span, scanstep, scaninttime)





        data = {'x': [], 'y': [], 'photon_counts': []}

        with nidaqmx.Task() as ci_task:

            #入力されたscanのパラメータを電圧値に変換(1V=10um)

            #x,yの範囲を指定

            x_start=center_x-x_span/2

            x_end=center_x+x_span/2

            y_start=center_y-y_span/2

            y_end=center_y+y_span/2

            #scaninttimeをmsからsに変換

            scaninttime_ms=scaninttime/1000

            #光子数を読み込むためのカウント

            ci_task.ci_channels.add_ci_count_edges_chan(

                "Dev1/ctr1",

                edge=Edge.RISING,

                initial_count=0,

                count_direction=CountDirection.COUNT_UP

            )

            #rm,inst=PIdev_connect()

            # PFI0端子の物理入力を指定

            ci_task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7"

            ci_task.start()

            #piezo controllerに接続

            #stage1 = PhysikInstrumente.PIE516("COM4")

            #xyの初期値に移動する

            

            mv1_cmd = '1MA'+str(x_start)

            

            self.inst.write(mv1_cmd) # At 1 axis, Move to Absolute value = x

            

            time.sleep(0.01)

            mv2_cmd = '2MA'+str(y_start)

            self.inst.write(mv2_cmd) # At 1 axis, Move to Absolute value = y

            

            y=y_start

            x=x_start

            #y_end_volに到達するまでループを回す

            # Loop until the voltage of ao2 reaches the final voltage

            



            while y <= y_end and not self.stop_flag:



                

                for x in np.arange(x_start, x_end+0.01, scanstep):

                    if self.stop_flag:

                        break



                    

                    #starttime=time.time()

                    x=round(x,1)

                    #move_toを使うとposition取得まで行うため時間がかかりすぎるので中身直接読みだした

                    #stage1._ensure_single_axis("B")

                    mv1_cmd = '1ma'+str(x)

                    self.inst.write(mv1_cmd) # At 1 axis, Move to Absolute value = x

                    #stage1.move_to(x,"B")

                    

                    #光子数を読み取る

                

                    initial_count = ci_task.read()

                    # scaninttime分待つ

                    time.sleep(scaninttime_ms)

                    # scaninttime_ms後のカウンタ値を読み取り

                    final_count = ci_task.read()

                                                                    

                    photon_counts=final_count-initial_count

                    # データを更新します

                    data['x'].append(x)

                    data['y'].append(y)

                    data['photon_counts'].append(photon_counts)

                    

                    

                    x_list = np.array(data['x'])

                    y_list = np.array(data['y'])

                    photon_counts = np.array(data['photon_counts'],dtype=float)

                    



                    heatmap, xedges, yedges = np.histogram2d(x_list, y_list, bins=(len(set(x_list)), len(set(y_list))),weights=photon_counts)

                    extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]

                    

                    self.axis2.cla()

                    self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot')

                    self.canvas2.draw()

                    QtWidgets.QApplication.processEvents()  # GUIの更新を強制



                    #endttime=time.time()

                    #print(endttime-starttime)

                              

                #y_volを上げる

                y=y+scanstep

                y=round(y,1)

                #stage1._ensure_single_axis("C")

                mv2_cmd = '2ma'+str(y)

                self.inst.write(mv2_cmd) # At 1 axis, Move to Absolute value = x

                 

                                    

                # Decrease the voltage of x from end to start

                for x in np.arange( x_end,x_start-0.01, -scanstep):

                    if self.stop_flag:

                        break

                    #stage1._ensure_single_axis("B")

                    mv1_cmd = '1ma'+str(x)

                    self.inst.write(mv1_cmd) # At 1 axis, Move to Absolute value = x

                    x=round(x,1)

                    #光子数を読み取る

                    #ci_task.start()

                    initial_count = ci_task.read()

                    # scaninttime分待つ

                    time.sleep(scaninttime_ms)

                    # scaninttime_ms後のカウンタ値を読み取り

                    final_count = ci_task.read()

                    #ci_task.stop()

                    photon_counts=final_count-initial_count

                    # データを更新します

                    data['x'].append(x)

                    data['y'].append(y)

                    data['photon_counts'].append(photon_counts)



                    

                    x_list = np.array(data['x'])

                    y_list = np.array(data['y'])

                    photon_counts = np.array(data['photon_counts'],dtype=float)

                    

                    heatmap, xedges, yedges = np.histogram2d(x_list, y_list, bins=(len(set(x_list)), len(set(y_list))),weights=photon_counts)

                    extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]

                    

                    self.axis2.cla()

                    self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot') 

                    self.canvas2.draw()

                    QtWidgets.QApplication.processEvents()  # GUIの更新を強制

                 

                # Increase the voltage of ao2 by step size

                y=y+scanstep

                y=round(y,1)

                #stage1._ensure_single_axis("C")

                mv2_cmd = '2ma'+str(y)

                self.inst.write(mv2_cmd) # At 1 axis, Move to Absolute value = x

                

                





           

            ci_task.stop()



        # ヒートマップを生成

        x = np.array(data['x'])

        y = np.array(data['y'])

        photon_counts = np.array(data['photon_counts'])

        heatmap, xedges, yedges = np.histogram2d(x, y, bins=(len(set(x)), len(set(y))), weights=photon_counts)

        extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]



        self.axis2.cla()

        self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot')

        self.canvas2.draw()



        self.save_confocal(center_x,center_y,data)

        return data





    #リアルタイムに共焦点像を表示（きれい、自動測定用）

    def show_clean_heatmap_real_time_automation(self,center_x,center_y):

        self.stop_flag=False

        

        # テキストボックスから値を取得

        

        x_span = float(self.textbox_x_span.text())

        y_span = float(self.textbox_y_span.text())

        scanstep = float(self.textbox_scanstep.text())

        scaninttime = float(self.textbox_scaninttime.text())



        # confocal関数を呼び出してデータを取得

        #data = confocal(center_x, center_y, x_span, y_span, scanstep, scaninttime)





        data = {'x': [], 'y': [], 'photon_counts': []}

        with nidaqmx.Task() as ci_task:

            with PhysikInstrumente.PIE516("COM4") as stage1:

                #入力されたscanのパラメータを電圧値に変換(1V=10um)

                #x,yの範囲を指定

                x_start=center_x-x_span/2

                x_end=center_x+x_span/2

                y_start=center_y-y_span/2

                y_end=center_y+y_span/2

                #scaninttimeをmsからsに変換

                scaninttime_ms=scaninttime/1000

                #光子数を読み込むためのカウント

                #光子数を読み込むためのカウント

                ci_task.ci_channels.add_ci_count_edges_chan(

                    "Dev1/ctr1",

                    edge=Edge.RISING,

                    initial_count=0,

                    count_direction=CountDirection.COUNT_UP

                )

                #rm,inst=PIdev_connect()

                # PFI0端子の物理入力を指定

                ci_task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7"

                ci_task.start()

                #piezo controllerに接続

                #stage1 = PhysikInstrumente.PIE516("COM4")

                #xyの初期値に移動する

                stage1.move_to(x_start,"B")

                stage1.move_to(y_start,"C")

                y=y_start

                x=x_start

                time.sleep(0.05)

                #y_end_volに到達するまでループを回す

                # Loop until the voltage of ao2 reaches the final voltage



                """initial_count = ci_task.read()

                # scaninttime分待つ

                time.sleep(scaninttime_ms)

                # scaninttime_ms後のカウンタ値を読み取り

                final_count = ci_task.read()

                

                

                

                photon_counts=final_count-initial_count

                # データを更新します

                data['x'].append(x)

                data['y'].append(y)

                data['photon_counts'].append(photon_counts)



                x_list = np.array(data['x'])

                y_list = np.array(data['y'])

                photon_counts = np.array(data['photon_counts'],dtype=float)



                heatmap, xedges, yedges = np.histogram2d(x_list, y_list,bins=(len(set(x_list)), len(set(y_list))),weights=photon_counts)

                extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]

                

                

                self.axis2.cla()

                self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot')

                self.canvas2.draw()

                QtWidgets.QApplication.processEvents()  # GUIの更新を強制"""

                

                while y <= y_end and not self.stop_flag:

                    # Increase the voltage of x from start to end

                    

                    

                    for x in np.arange(x_start, x_end+0.01, scanstep):

                        if self.stop_flag:

                            break

                        #starttime=time.time()

                        x=round(x,1)

                        #move_toを使うとposition取得まで行うため時間がかかりすぎるので中身直接読みだした

                        #stage1._ensure_single_axis("B")

                        stage1.set_axis("MOV",x,"B")

                        time.sleep(0.1)

                        #stage1.move_to(x,"B")

                        

                        #光子数を読み取る

                    

                        initial_count = ci_task.read()

                        # scaninttime分待つ

                        time.sleep(scaninttime_ms)

                        # scaninttime_ms後のカウンタ値を読み取り

                        final_count = ci_task.read()

                                                                        

                        photon_counts=final_count-initial_count

                        # データを更新します

                        data['x'].append(x)

                        data['y'].append(y)

                        data['photon_counts'].append(photon_counts)

                        

                       

                        x_list = np.array(data['x'])

                        y_list = np.array(data['y'])

                        photon_counts = np.array(data['photon_counts'],dtype=float)

                        



                        heatmap, xedges, yedges = np.histogram2d(x_list, y_list, bins=(len(set(x_list)), len(set(y_list))),weights=photon_counts)

                        extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]

                        

                        self.axis2.cla()

                        self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot')

                        self.canvas2.draw()

                        QtWidgets.QApplication.processEvents()  # GUIの更新を強制



                        #endttime=time.time()

                        #print(endttime-starttime)

                                            

                    #y_volを上げる

                    y=y+scanstep

                    y=round(y,1)

                    #stage1._ensure_single_axis("C")

                    stage1.set_axis("MOV",y,"C")

                    time.sleep(0.1)

                                       

                    # Decrease the voltage of x from end to start

                    for x in np.arange( x_end,x_start-0.01, -scanstep):

                        if self.stop_flag:

                            break

                        #stage1._ensure_single_axis("B")

                        stage1.set_axis("MOV",x,"B")

                        time.sleep(0.1)

                        x=round(x,1)

                        #光子数を読み取る

                        #ci_task.start()

                        initial_count = ci_task.read()

                        # scaninttime分待つ

                        time.sleep(scaninttime_ms)

                        # scaninttime_ms後のカウンタ値を読み取り

                        final_count = ci_task.read()

                        #ci_task.stop()

                        photon_counts=final_count-initial_count

                        # データを更新します

                        data['x'].append(x)

                        data['y'].append(y)

                        data['photon_counts'].append(photon_counts)



                        

                        x_list = np.array(data['x'])

                        y_list = np.array(data['y'])

                        photon_counts = np.array(data['photon_counts'],dtype=float)

                        

                        heatmap, xedges, yedges = np.histogram2d(x_list, y_list,bins=(len(set(x_list)), len(set(y_list))),weights=photon_counts)

                        extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]

                        

                        self.axis2.cla()

                        self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot') 

                        self.canvas2.draw()

                        QtWidgets.QApplication.processEvents()  # GUIの更新を強制



                    # Increase the voltage of ao2 by step size

                    y=y+scanstep

                    y=round(y,1)

                    #stage1._ensure_single_axis("C")

                    stage1.set_axis("MOV",y,"C")

                    time.sleep(0.1)

                stage1.close()       



            ci_task.stop()

        



        # ヒートマップを生成

        x = np.array(data['x'])

        y = np.array(data['y'])

        photon_counts = np.array(data['photon_counts'])

        heatmap, xedges, yedges = np.histogram2d(x, y,bins=(len(set(x)), len(set(y))),weights=photon_counts)

        extent = [xedges[0], xedges[-1], yedges[0], yedges[-1]]



        self.axis2.cla()

        self.axis2.imshow(heatmap.T, extent=extent, origin='lower', cmap='hot')

        self.canvas2.draw()



        self.save_confocal(center_x,center_y,data)

        return data



    def flip(self):

        # デバイスファインダーを開く

        with nidaqmx.Task() as task:

            # アナログ出力チャンネルを追加

            task.ao_channels.add_ao_voltage_chan('Dev1/ao0', min_val=0, max_val=2)



            # 初期電圧を設定（2V）

            task.write(2)



            # ユーザーがボタンを押すまで待つ（ここでは仮にinput関数を使用）

            #input("Press Enter to change the voltage to 0V...")



            # 電圧を0Vに変更

            task.write(0)





    def closeEvent(self, event):

        PIdev_disconnect(self.rm)

        event.accept()

 

    



    #発光カウントの時間トレースを保存(波長も保存)

    def intensity_timetrace(self):

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()





        time.sleep(1)

        acm_time = float(self.textbox_acmtime.text()) / 1000  # msを秒に変換

        total_time= float(self.textbox_total_time.text())

        exc_power=float(self.textbox_exc_power.text())

        with nidaqmx.Task() as ao_task, nidaqmx.Task() as ci_task:

                #光子数を読み込むためのカウント

            ci_task.ci_channels.add_ci_count_edges_chan(

                "Dev1/ctr1",

                edge=Edge.RISING,

                initial_count=0,

                count_direction=CountDirection.COUNT_UP

            )

            #rm,inst=PIdev_connect()

            # PFI0端子の物理入力を指定

            ci_task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7" # 光子数カウントのチャンネル

            ci_task.start()

            time_sec=0

            for time_sec in np.arange(0, total_time, acm_time):

               

                initial_count = ci_task.read()

                # 積算時間待つ

                time.sleep(acm_time)

                # 積算時間後のカウンタ値を読み取り

                final_count = ci_task.read()

                #カウントの算出

                counts=final_count-initial_count

                photoncounts_list.append(counts)



                time_list.append(time_sec)

            filename="photon_counts_"+str(exc_power)+"uW_"+str(acm_time)+"s"

            write_list_to_file3(filename,time_list, photoncounts_list)

        time_list.clear()

        photoncounts_list.clear()

        wavelength_list.clear()

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()



    #偏光依存性の発光カウントの時間トレースを保存(波長も保存)

    def intensity_timetrace_pol(self,deg):

        

        acm_time = float(self.textbox_acmtime.text()) / 1000  # msを秒に変換

        total_time= float(self.textbox_total_time.text())

        exc_power=float(self.textbox_exc_power.text())

        with nidaqmx.Task() as ao_task, nidaqmx.Task() as ci_task:

            #光子数を読み込むためのカウント

            ci_task.ci_channels.add_ci_count_edges_chan(

                "Dev1/ctr1",

                edge=Edge.RISING,

                initial_count=0,

                count_direction=CountDirection.COUNT_UP

            )

            #rm,inst=PIdev_connect()

            # PFI0端子の物理入力を指定

            ci_task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7" # 光子数カウントのチャンネル

            ci_task.start()

            time_sec=0

            for time_sec in np.arange(0, total_time, acm_time):

                initial_count = ci_task.read()

                # 積算時間待つ

                time.sleep(acm_time)

                # 積算時間後のカウンタ値を読み取り

                final_count = ci_task.read()

                #カウントの算出

                counts=final_count-initial_count



                time_list.append(time_sec)

            filename="photon_counts_"+str(exc_power)+"uW_"+str(acm_time)+"s"+str(deg)+"degree"

            write_list_to_file3(filename,time_list)

        time_list.clear()

        photoncounts_list.clear()

        wavelength_list.clear()



        #偏光依存性の発光カウントの時間トレースを保存(波長も保存)

    

    def intensity_timetrace_pow(self,pow):

        

        acm_time = float(self.textbox_acmtime.text()) / 1000  # msを秒に変換

        total_time= float(self.textbox_total_time.text())

        exc_power=float(self.textbox_exc_power.text())

        with nidaqmx.Task() as ao_task, nidaqmx.Task() as ci_task:

            ci_task.ci_channels.add_ci_count_edges_chan("Dev1/ctr0")  # 光子数カウントのチャンネル

            ci_task.start()

            time_sec=0

            for time_sec in np.arange(0, total_time, acm_time):



                initial_count = ci_task.read()

                # 積算時間待つ

                time.sleep(acm_time)

                # 積算時間後のカウンタ値を読み取り

                final_count = ci_task.read()

                #カウントの算出

                counts=final_count-initial_count

                photoncounts_list.append(counts)



                time_list.append(time_sec)

            filename="photon_counts_"+str(pow)+"uW_"+str(acm_time)+"s"

            write_list_to_file3(filename,time_list, photoncounts_list)

        time_list.clear()

        photoncounts_list.clear()

        wavelength_list.clear()



    #偏光依存性の測定

    def pol_dep(self):

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()



        time.sleep(1)



        rm = pyvisa.ResourceManager() #インスタンス生成

        #ls_visa = rm.list_resources() #PCに接続された機器のVISAリソース名取得

        inst = rm.open_resource('GPIB0::12::INSTR')

        i=int(self.textbox_anglestep.text())

        if self.pol==1:

            for deg in np.arange(0,360,i):

                pulse=deg*8000

                command="A:1+P"+str(pulse)

                print(inst.query(command))

                print(inst.query('G:'))

                time.sleep(15)

                self.acq_spectrum_pol(deg)

                self.intensity_timetrace_pol(deg)

        else:

            for deg in np.arange(0,360,i):

                pulse=deg*8000

                command="A:1+P"+str(pulse)

                print(inst.query(command))

                print(inst.query('G:'))

                time.sleep(15)

                self.intensity_timetrace_pol(deg)

        inst.close()

        rm.close()

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()





    def changepolset(self,state):

        if state==2:

            self.pol=2

            #カウントの偏光依存だけ

        else:

            self.pol=1

            #スペクトルの偏光依存も

    

    def save_confocal(self,center_x,center_y,data):

        # 今日の日付を取得します

        today = datetime.today().date()

        

        # 日付を文字列に変換します

        date_str = today.strftime('%Y-%m-%d')



        # 日付の名前のフォルダを作成します

        os.makedirs(date_str, exist_ok=True)

        samplename=str(self.textbox_samplename.text())

        #intからstrに変換

        center_x_str=str(center_x)

        center_y_str=str(center_y)

        # テキストファイルの名前を指定します

        filename = f"{samplename}_{center_x_str}_{center_y_str}"

        global file_path

        # ファイルのフルパスを作成します

        file_path = os.path.join(date_str,filename)



        # テキストをファイルに書き込みます

        with open(file_path+".txt", 'w') as f:

            f.write(json.dumps(data))

        inttime=float(self.textbox_scaninttime.text())

        df=pd.DataFrame(data)

        df['x']=df['x'].round(2)

        df['x']=df['x'].round(2)

        df['photon_counts']=df['photon_counts']/inttime

        # xとyの値を0-10の範囲に手動でスケーリング

        scaler = MinMaxScaler(feature_range=(0, 10))

        df[['x_scaled', 'y_scaled']] = scaler.fit_transform(df[['x', 'y']])



        # ピボットテーブルを作成して、x_scaledとy_scaledをインデックスに、photoncountsを値にする

        heatmap_data = df.pivot_table(index='y_scaled', columns='x_scaled', values='photon_counts', aggfunc='mean')



        # フォントサイズを設定

        plt.rcParams.update({'font.size': 22})



        # ヒートマップを作成

        plt.figure(figsize=(6, 5))

        X, Y = np.meshgrid(heatmap_data.columns, heatmap_data.index)

        plt.pcolormesh(X, Y, heatmap_data, shading='auto', cmap='hot')

        cbar = plt.colorbar()

        cbar.set_label('Photon counts(kcps)', fontsize=22)  # カラーマップにラベルを追加



        plt.xlabel('x (µm)', fontsize=22)

        plt.ylabel('y (µm)', fontsize=22)



        # 軸の目盛りの間隔を5刻みに設定し、ラベルを0, 5, 10に設定

        plt.xticks(ticks=np.linspace(0, 10, 3), labels=[0, 5, 10], fontsize=22)

        plt.yticks(ticks=np.linspace(0, 10, 3), labels=[0, 5, 10], fontsize=22)



        # 軸の範囲を0から10に設定

        plt.xlim(0, 10)

        plt.ylim(0, 10)



        plt.tight_layout()

        plt.savefig(file_path+".png")



    #自動測定の関数

    def auto_measurement(self):

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()





        startx=float(self.textbox_x_start.text())

        endx=int(self.textbox_x_end.text())

        starty=int(self.textbox_y_start.text())

        endy=int(self.textbox_y_end.text())

        xspan=int(self.textbox_x_span.text())

        yspan=int(self.textbox_y_span.text())

        scanstep=float(self.textbox_scanstep.text())

        scaninttime=int(self.textbox_scaninttime.text())

        ratio=int(self.textbox_ratio.text())

        thre=int(self.textbox_threshhold.text())

        y=starty

        while y<endy+1:

            for x in np.arange(startx,endx+1,xspan):

                print(x,y)

                #print(y)

                local_maxima_position=self.find_local_maxima2(x,y,xspan,yspan,ratio,scanstep,scaninttime,thre)

                data = pd.DataFrame(local_maxima_position)

                

                if not data.empty:

                    x_pos=np.array(data[0])

                    y_pos=np.array(data[1])

                

                    for i in range(len(x_pos)):

                        print(x_pos[i],y_pos[i])

                        mv1_cmd = '1ma'+str(x_pos[i])

                        self.inst.write(mv1_cmd) # At 1 axis, Move to Absolute value = x

                        mv2_cmd = '2ma'+str(y_pos[i])

                        self.inst.write(mv2_cmd)

                        self.optimize_automation()

                        self.acq_spectrum()

                if x==endx:

                    y=y+yspan

        

        # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()

    

    def find_local_maxima2(self,center_x,center_y,x_span,y_span,ratio,scanstep,scaninttime,thre):

        # ローカルマキシマムを見つける

        data=self.show_heatmap_real_time_auto(center_x,center_y)

        self.save_confocal(center_x,center_y,data)

        data = pd.DataFrame(data)

        x=np.array(data["x"])

        y=np.array(data["y"])

        photon_counts=np.array(data["photon_counts"])

        min_counts=min(photon_counts)

        if thre>min_counts*ratio:

            threshhold=thre

        else:

            threshhold=min_counts*ratio

        # 全ての点から局所最大値を見つける

        local_maxima_indices = argrelextrema(photon_counts, np.greater)



        # 局所最大値のx, y座標とphoton_countsを取得する

        local_maxima_x = x[local_maxima_indices]

        local_maxima_y = y[local_maxima_indices]

        local_maxima_photon_counts = photon_counts[local_maxima_indices]

        print(local_maxima_x)

        # 局所最大値のphoton_countsが閾値を超えているかどうかを確認する

        upper_threshold=50000

        exceed_threshold_indices = np.where((local_maxima_photon_counts > threshhold) & (local_maxima_photon_counts < upper_threshold))





        # 閾値を超える局所最大値のx, y座標とphoton_countsを取得する

        local_maxima_x_exceed_threshold = local_maxima_x[exceed_threshold_indices]

        local_maxima_y_exceed_threshold = local_maxima_y[exceed_threshold_indices]

        local_maxima_photon_counts_exceed_threshold = local_maxima_photon_counts[exceed_threshold_indices]

        #print(local_maxima_x_exceed_threshold,local_maxima_y_exceed_threshold ,local_maxima_photon_counts_exceed_threshold)

        # 閾値を超える局所最大値の座標

        #local_maxima_coords = np.array(list(zip(local_maxima_x_exceed_threshold, local_maxima_y_exceed_threshold)))

        # 結果を保存するためのリストを初期化

        result = []

        # (x, y, photoncounts)のタプルのリストを作成

        if local_maxima_x_exceed_threshold.size>0 and local_maxima_y_exceed_threshold.size>0 and local_maxima_photon_counts_exceed_threshold.size>0:



            points = list(zip(local_maxima_x_exceed_threshold, local_maxima_y_exceed_threshold, local_maxima_photon_counts_exceed_threshold))



            # photoncountsで降順に点をソート

            points.sort(key=lambda point: point[2], reverse=True)



        



            # ソートされた点に対して反復処理を行う

            for point in points:

                # 結果のリストが空の場合、点を結果のリストに追加

                if not result:

                    result.append(point)

                else:

                    # 点と結果リスト内の点との距離を計算

                    distances = [np.sqrt((point[0] - result_point[0])**2 + (point[1] - result_point[1])**2) for result_point in result]

                    

                    # 最小距離が2より大きい場合、点を結果リストに追加

                    if min(distances) > 2:

                        result.append(point)

        

    

        # 結果リストをx, y, photoncountsに分解

        try:

            result_x, result_y, result_photoncounts = zip(*result)

            # 結果を表示

            print("x:", result_x)

            print("y:", result_y)

            print("photoncounts:", result_photoncounts)

            return result

        except:

            return result

                

    #spectrumを取得する関数

    def acq_spectrum(self):

                # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()

        spectrum_duration=int(self.textbox_spe_time.text())

        samplename=str(self.textbox_samplename.text())



        window_spectrum = gw.getWindowsWithTitle('172.0.0.2')[0]





        # ウィンドウが最小化されている場合、それを復元する

        if window_spectrum.isMinimized:

            window_spectrum.restore()



        window_spectrum.activate()

        time.sleep(0.5)

        pyautogui.press('F5')

        time.sleep(0.5)

        pyautogui.press('enter')

        time.sleep(spectrum_duration+30)

        location_spectrum_close = pyautogui.locateOnScreen("./buttons/save_spectrum.PNG", confidence=0.9)

        L_spe_close, T_spe_close,W_spe_close,H_spe_close=location_spectrum_close

        pyautogui.moveTo(L_spe_close+10,T_spe_close+5)

        time.sleep(0.5)

        pyautogui.click()

        time.sleep(0.5)

        time.sleep(0.5)

        xpos=str(self.inst.query("1TP")).lstrip("+").rstrip("\n\r")

        ypos=str(self.inst.query("2TP")).lstrip("+").rstrip("\n\r")

        pyautogui.write(samplename+"-"+xpos+"-"+ypos)

        time.sleep(3)

        pyautogui.press("enter")

        time.sleep(0.5)

        pyautogui.press("enter")

        time.sleep(0.5)

        #開かれたスペクトルを閉じる

        try:

            

            location_spectrum_close = pyautogui.locateOnScreen("./buttons/spe_close.PNG", confidence=0.9)

            L_spe_close, T_spe_close,W_spe_close,H_spe_close=location_spectrum_close

            pyautogui.moveTo(L_spe_close+30,T_spe_close+15)

            time.sleep(0.5)

            pyautogui.click()

            time.sleep(0.5)

            window_spectrum.minimize()

        except:

            window_spectrum.minimize()

    

    #spectrumを取得する関数

    def acq_spectrum_pol(self,angle):

        spectrum_duration=int(self.textbox_spe_time.text())

        samplename=str(self.textbox_samplename.text())

        if self.spe==106:

            window_spectrum = gw.getWindowsWithTitle('10.249.99.40')[0]

        if self.spe==54:

            window_spectrum = gw.getWindowsWithTitle('10.249.99.54')[0]

        # ウィンドウが最小化されている場合、それを復元する

        if window_spectrum.isMinimized:

            window_spectrum.restore()



        window_spectrum.activate()

        time.sleep(0.5)

        pyautogui.press('F5')

        time.sleep(0.5)

        pyautogui.press('enter')

        time.sleep(spectrum_duration+30)

        pyautogui.hotkey("ctrl","s")

        time.sleep(0.5)

        stage1=PhysikInstrumente.PIE516("COM4")

        x_pos=stage1.query_axis("POS?",axis="B",kind="float")

        xpos=str(round(x_pos,1))

        y_pos=stage1.query_axis("POS?",axis="C",kind="float")

        ypos=str(round(y_pos,1))

        stage1.close()

        angle=str(angle)

        pyautogui.write(samplename+"-"+xpos+"-"+ypos+"-"+angle)

        time.sleep(0.5)

        pyautogui.press("enter")

        time.sleep(0.5)

        pyautogui.press("enter")

        time.sleep(0.5)

        #開かれたスペクトルを閉じる

        try:

            if self.spe==106:

                location_spectrum_close = pyautogui.locateOnScreen("./button/spe_close.PNG", confidence=0.9)

                L_spe_close, T_spe_close,W_spe_close,H_spe_close=location_spectrum_close

                pyautogui.moveTo(L_spe_close+30,T_spe_close+15)

                time.sleep(0.5)

                pyautogui.click()

                time.sleep(0.5)

                window_spectrum.minimize()

            else:

                location_spectrum_close = pyautogui.locateOnScreen("./button/spe_close.PNG", confidence=0.9)

                L_spe_close, T_spe_close,W_spe_close,H_spe_close=location_spectrum_close

                pyautogui.moveTo(L_spe_close+30,T_spe_close+15)

                time.sleep(0.5)

                pyautogui.click()

                time.sleep(0.5)

                window_spectrum.minimize()

        except:

            window_spectrum.minimize()



    #spectrumを取得する関数

    def acq_spectrum_pow(self,pow):

        spectrum_duration=int(self.textbox_spe_time.text())

        samplename=str(self.textbox_samplename.text())

        if self.spe==106:

            window_spectrum = gw.getWindowsWithTitle('10.249.99.40')[0]

        if self.spe==54:

            window_spectrum = gw.getWindowsWithTitle('10.249.99.54')[0]

        # ウィンドウが最小化されている場合、それを復元する

        if window_spectrum.isMinimized:

            window_spectrum.restore()



        window_spectrum.activate()

        time.sleep(0.5)

        pyautogui.press('F5')

        time.sleep(0.5)

        pyautogui.press('enter')

        time.sleep(spectrum_duration+30)

        pyautogui.hotkey("ctrl","s")

        time.sleep(0.5)

        stage1=PhysikInstrumente.PIE516("COM4")

        x_pos=stage1.query_axis("POS?",axis="B",kind="float")

        xpos=str(round(x_pos,1))

        y_pos=stage1.query_axis("POS?",axis="C",kind="float")

        ypos=str(round(y_pos,1))

        stage1.close()

        pow=str(pow)

        pyautogui.write(samplename+"-"+xpos+"-"+ypos+"-"+pow+"uW")

        time.sleep(0.5)

        pyautogui.press("enter")

        time.sleep(0.5)

        pyautogui.press("enter")

        time.sleep(0.5)

        #開かれたスペクトルを閉じる

        try:

            if self.spe==106:

                location_spectrum_close = pyautogui.locateOnScreen("./button/spe_close.PNG", confidence=0.9)

                L_spe_close, T_spe_close,W_spe_close,H_spe_close=location_spectrum_close

                pyautogui.moveTo(L_spe_close+30,T_spe_close+15)

                time.sleep(0.5)

                pyautogui.click()

                time.sleep(0.5)

                window_spectrum.minimize()

            else:

                location_spectrum_close = pyautogui.locateOnScreen("./button/spe_close.PNG", confidence=0.9)

                L_spe_close, T_spe_close,W_spe_close,H_spe_close=location_spectrum_close

                pyautogui.moveTo(L_spe_close+30,T_spe_close+15)

                time.sleep(0.5)

                pyautogui.click()

                time.sleep(0.5)

                window_spectrum.minimize()

        except:

            window_spectrum.minimize()



    #位置の最適化

    def optimize_automation(self):

        

        time.sleep(0.1)

        x_opt_list=[]

        photoncounts_x_opt_list=[]

        y_opt_list=[]

        photoncounts_y_opt_list=[]

        z_opt_list=[]

        photoncounts_z_opt_list=[]

        with nidaqmx.Task() as ci_task:

            

            #光子数を読み込むためのカウント

            ci_task.ci_channels.add_ci_count_edges_chan(

                "Dev1/ctr1",

                edge=Edge.RISING,

                initial_count=0,

                count_direction=CountDirection.COUNT_UP

            )

            ci_task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7"

            #現在の位置を取得

            x_cur=float(self.inst.query("1TP"))

            for x in np.arange( x_cur-0.5,x_cur+0.5, 0.05):

                mv1_cmd = '1ma'+str(x)

                self.inst.write(mv1_cmd)

                ci_task.start()

                initial_count = ci_task.read()

                # scaninttime分待つ

                time.sleep(0.5)

                # scaninttime_ms後のカウンタ値を読み取り

                final_count = ci_task.read()

                ci_task.stop()

                photoncounts=final_count-initial_count

                x_opt_list.append(x)

                photoncounts_x_opt_list.append(photoncounts)

            x_opt=self.gaussian_fit(x_opt_list,photoncounts_x_opt_list,x_cur)

            mv1_cmd = '1ma'+str(x_opt)

            self.inst.write(mv1_cmd)

            

            y_cur=float(self.inst.query("2TP"))

            for y in np.arange( y_cur-0.5,y_cur+0.5, 0.05):

                mv2_cmd = '2ma'+str(y)

                self.inst.write(mv2_cmd)

                ci_task.start()

                initial_count = ci_task.read()

                # scaninttime分待つ

                time.sleep(0.5)

                # scaninttime_ms後のカウンタ値を読み取り

                final_count = ci_task.read()

                ci_task.stop()

                photoncounts=final_count-initial_count

                y_opt_list.append(y)

                photoncounts_y_opt_list.append(photoncounts)

            y_opt=self.gaussian_fit(y_opt_list,photoncounts_y_opt_list,y_cur)

            mv2_cmd = '2ma'+str(y_opt)

            self.inst.write(mv2_cmd)

            

            z_cur=float(self.inst.query("3TP"))

            for z in np.arange( z_cur-1,z_cur+1, 0.05):

                mv3_cmd = '3ma'+str(z)

                self.inst.write(mv3_cmd)

                ci_task.start()

                initial_count = ci_task.read()

                # scaninttime分待つ

                time.sleep(0.5)

                # scaninttime_ms後のカウンタ値を読み取り

                final_count = ci_task.read()

                ci_task.stop()

                photoncounts=final_count-initial_count

                z_opt_list.append(z)

                photoncounts_z_opt_list.append(photoncounts)

            z_opt=self.gaussian_fit(z_opt_list,photoncounts_z_opt_list,z_cur)

            mv3_cmd = '3ma'+str(z_opt)

            self.inst.write(mv3_cmd)



    #位置の最適化

    def optimize(self):

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()





        time.sleep(0.1)

        x_opt_list=[]

        photoncounts_x_opt_list=[]

        y_opt_list=[]

        photoncounts_y_opt_list=[]

        z_opt_list=[]

        photoncounts_z_opt_list=[]

        with nidaqmx.Task() as ci_task:

            

            #光子数を読み込むためのカウント

            ci_task.ci_channels.add_ci_count_edges_chan(

                "Dev1/ctr1",

                edge=Edge.RISING,

                initial_count=0,

                count_direction=CountDirection.COUNT_UP

            )

            ci_task.ci_channels.all.ci_count_edges_term = "/Dev1/PFI7"

            #現在の位置を取得

            x_cur=float(self.inst.query("1TP"))

            for x in np.arange( x_cur-0.5,x_cur+0.5, 0.05):

                mv1_cmd = '1ma'+str(x)

                self.inst.write(mv1_cmd)

                ci_task.start()

                initial_count = ci_task.read()

                # scaninttime分待つ

                time.sleep(0.5)

                # scaninttime_ms後のカウンタ値を読み取り

                final_count = ci_task.read()

                ci_task.stop()

                photoncounts=final_count-initial_count

                x_opt_list.append(x)

                photoncounts_x_opt_list.append(photoncounts)

            

            self.axis3.cla()

            self.axis3.plot(x_opt_list, photoncounts_x_opt_list, marker='o', linestyle='-', color='b')  # 点と線を描画

            self.canvas3.draw() 

            x_opt=self.gaussian_fit(x_opt_list,photoncounts_x_opt_list,x_cur)

            mv1_cmd = '1ma'+str(x_opt)

            self.inst.write(mv1_cmd)

            

            y_cur=float(self.inst.query("2TP"))

            for y in np.arange( y_cur-0.5,y_cur+0.5, 0.05):

                mv2_cmd = '2ma'+str(y)

                self.inst.write(mv2_cmd)

                ci_task.start()

                initial_count = ci_task.read()

                # scaninttime分待つ

                time.sleep(0.5)

                # scaninttime_ms後のカウンタ値を読み取り

                final_count = ci_task.read()

                ci_task.stop()

                photoncounts=final_count-initial_count

                y_opt_list.append(y)

                photoncounts_y_opt_list.append(photoncounts)

            self.axis4.cla()    

            self.axis4.plot(y_opt_list, photoncounts_y_opt_list, marker='o', linestyle='-', color='b')  # 点と線を描画

            self.canvas3.draw()

            y_opt=self.gaussian_fit(y_opt_list,photoncounts_y_opt_list,y_cur)

            mv2_cmd = '2ma'+str(y_opt)

            self.inst.write(mv2_cmd)

            

            z_cur=float(self.inst.query("3TP"))

            for z in np.arange( z_cur-1.5,z_cur+1.5, 0.1):

                mv3_cmd = '3ma'+str(z)

                self.inst.write(mv3_cmd)

                ci_task.start()

                initial_count = ci_task.read()

                # scaninttime分待つ

                time.sleep(0.5)

                # scaninttime_ms後のカウンタ値を読み取り

                final_count = ci_task.read()

                ci_task.stop()

                photoncounts=final_count-initial_count

                z_opt_list.append(z)

                photoncounts_z_opt_list.append(photoncounts)

            self.axis5.cla()

            self.axis5.plot(z_opt_list, photoncounts_z_opt_list, marker='o', linestyle='-', color='b')  # 点と線を描画

            self.canvas3.draw()

            z_opt=self.gaussian_fit(z_opt_list,photoncounts_z_opt_list,z_cur)

            mv3_cmd = '3ma'+str(z_opt)

            self.inst.write(mv3_cmd)



                    # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()

    



    #基本的には周囲を少し動かして位置と光子数でガウシアンフィッティングを行うが、ガウシアンのピークがずらした範囲からずれている場合、その中の最大を与えた座標を返し値とする。

    def gaussian_fit(self,x_list,y_list,start):

        def gauss(x,xmax,sigma):

                a=max(y_list)

                return a*np.exp(-(x - xmax)**2 / (2*sigma**2))

        

        para_ini=[start,0.3]

        try:

            para_opt, cov = scipy.optimize.curve_fit(gauss, x_list, y_list, para_ini)

            print(para_opt[0])

            if para_opt[0]<start+2 and para_opt[0]>start-2:

                return para_opt[0]

            else:

                # y_listの最大値のインデックスを取得

                max_y_index = y_list.index(max(y_list))

                # 対応するx_listの値を返す

                return x_list[max_y_index]

        except:

            print("fail_optimization><")

            # y_listの最大値のインデックスを取得

            max_y_index = y_list.index(max(y_list))

            # 対応するx_listの値を返す

            return x_list[max_y_index]

    

    #optimizationのループ

    def toggle_optimization(self):

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()

        #ピエゾとの接続を切る

        self.inst.close()

        self.rm.close()

        if self.is_running:

            # スレッドを停止

            self.is_running = False

            self.start_stop_button.setText("Opt_Start")

            self.optimization_thread.stop()

            self.optimization_thread.wait()

            #ピエゾとの再接続

            self.rm, self.inst = PIdev_connect()

            #光子数プロットの再開

            self.update_figure_thread = UpdateFigureThread()

            self.update_figure_thread.data_updated.connect(self.update_figure)

            self.update_figure_thread.start()

        else:

            # スレッドを開始

            self.is_running = True

            self.start_stop_button.setText("Opt_Stop")

            self.optimization_thread.start()





    #cancelボタンの設定

    def stop_process(self):

        self.stop_flag = True



    #AOMの設定

    def toggle_voltage(self):

        with nidaqmx.Task() as ao_task:

            ao_task.ao_channels.add_ao_voltage_chan("Dev1/ao1") #532のONOFFの設定

            if self.is_on:

                ao_task.write(0)

                self.is_on = False

                self.toggle_button.setText('AOM On')

            else:

                ao_task.write(3)

                self.is_on = True

                self.toggle_button.setText('AOM Off')



    #powermeterの読み込み

    def read_power(self):

        pow_list=[]

        try:

            OphirCOM = win32com.client.Dispatch("OphirLMMeasurement.CoLMMeasurement")

            # Stop & Close all devices

            OphirCOM.StopAllStreams() 

            OphirCOM.CloseAll()

            # Scan for connected Devices

            DeviceList = OphirCOM.ScanUSB()

            print(DeviceList)

            for Device in DeviceList:   	# if any device is connected

                DeviceHandle = OphirCOM.OpenUSBDevice(Device)	# open first device

                exists = OphirCOM.IsSensorExists(DeviceHandle, 0)

            if exists:

                print('\n----------Data for S/N {0} ---------------'.format(Device))



            # An Example for Range control. first get the ranges

            ranges = OphirCOM.GetRanges(DeviceHandle, 0)

            print (ranges)

            # change range at your will

            if ranges[0] > 0:

                newRange = ranges[0]-1

            else:

                newRange = ranges[0]+1

            # set new range

            newRange=0

            #OphirCOM.SetRange(DeviceHandle, 0, newRange)

            

            # An Example for data retrieving

            OphirCOM.StartStream(DeviceHandle, 0)		# start measuring

            for i in range(10):		

                time.sleep(.2)				# wait a little for data

                data = OphirCOM.GetData(DeviceHandle, 0)

                if len(data[0]) > 0:		# if any data available, print the first one from the batch

                    print('Reading = {0}, TimeStamp = {1}, Status = {2} '.format(data[0][0] ,data[1][0] ,data[2][0]))

                    power_list.append(data[0][0])

                    power=mean(power_list)

            else:

                print('\nNo Sensor attached to {0} !!!'.format(Device))

        except OSError as err:

            print("OS error: {0}".format(err))

        except:

            traceback.print_exc()

        return power

        

    def rotate_ND_clock(self, pulse_count):

        pulse_frequency = 100  # パルスの周波数 (Hz)

        pulse_duty_cycle = 0.5  # パルスのデューティサイクル (0.0 - 1.0)

        with nidaqmx.Task() as task:

            task.co_channels.add_co_pulse_chan_freq("Dev1/ctr0", freq=pulse_frequency, duty_cycle=pulse_duty_cycle)

            task.timing.cfg_implicit_timing(sample_mode=AcquisitionType.FINITE, samps_per_chan=pulse_count)

            # パルスの出力

            task.start()

            task.wait_until_done()

            task.stop()



    def rotate_ND_counter_clock(self, pulse_count):

        pulse_frequency = 100  # パルスの周波数 (Hz)

        pulse_duty_cycle = 0.5  # パルスのデューティサイクル (0.0 - 1.0)

        with nidaqmx.Task() as task:

            task.co_channels.add_co_pulse_chan_freq("Dev1/ctr1", freq=pulse_frequency, duty_cycle=pulse_duty_cycle)

            task.timing.cfg_implicit_timing(sample_mode=AcquisitionType.FINITE, samps_per_chan=pulse_count)

            # パルスの出力

            task.start()

            task.wait_until_done()

            task.stop()





    def pow_dep_spe(self):

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()



        if hasattr(self, 'update_wavelength_thread') and self.update_wavelength_thread.isRunning():

            self.update_wavelength_thread.stop()

            self.update_wavelength_thread.wait()

        time.sleep(0.1)

        power_list=self.combo.checked_items()

        print(power_list)

        if self.pol==1:

            for i in power_list:

                print(i)

                self.adjust_power_auto(i)

                self.optimize_automation()

                self.intensity_timetrace_pow(i)

                self.acq_spectrum_pow(i)

        else:

            for i in power_list:

                print(i)

                self.adjust_power_auto(i)

                self.optimize_automation()

                self.intensity_timetrace_pow(i)

                # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()



    #強度依存性を自動で測定するときの強度の自動調整

    def adjust_power_auto(self,i):

        self.insert_powermeter()

        

        #print(ratio,offset)

        target = i*10**(-6)

        tolerance=target/10

  

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()



        if hasattr(self, 'update_wavelength_thread') and self.update_wavelength_thread.isRunning():

            self.update_wavelength_thread.stop()

            self.update_wavelength_thread.wait()

        time.sleep(10)

        

        # Initialze a instrument object. You might have to change the LIBname or product_id.

        ##nd = Newport_1918c(

            #LIBNAME=r'C:\Program Files\Newport\Newport USB Driver\Bin\usbdll.dll', product_id=0xCEC7)

        selected_option=self.combo_wavelength.currentText()

        if selected_option=="532nm":

            wavelength=532

        elif selected_option=="740nm":

            wavelength=740

        elif selected_option=="685nm":

            wavelength=685

        elif selected_option=="other":

            wavelength=self.textbox_wavelength.text()

        i=0

        while i<50:

            #nd.write("PM:channel 2")

            [actualwavelength, power, std_power] = nd.read_buffer(wavelength,10,1)

            print(f"Current power: {power}")

            i+=1

            if abs(power - target) <= tolerance:

                print("Target power reached.")

                break

            elif abs(power - target) >= tolerance*2:

                pulse_count = 10  # 出力するパルスの数

                self.rotate_ND_clock(pulse_count)

                time.sleep(0.1)

            elif power< target:

                pulse_count=2

                self.rotate_ND_counter_clock(pulse_count)

                time.sleep(0.1)

            else:

                pulse_count=2

                self.rotate_ND_clock(pulse_count)

                time.sleep(0.1)   

        self.exsert_powermeter()

        time.sleep(10)            



    

    # 強度調整の関数（時計回りで強度が落ちて、反時計回りで強度が上がる)

    def adjust_power(self):

        self.insert_powermeter()

        

        #print(ratio,offset)

        target = float(self.textbox_exc_power.text())*10**(-6)

        tolerance=target/10

  

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()



        if hasattr(self, 'update_wavelength_thread') and self.update_wavelength_thread.isRunning():

            self.update_wavelength_thread.stop()

            self.update_wavelength_thread.wait()

        time.sleep(10)

        

        # Initialze a instrument object. You might have to change the LIBname or product_id.

        #nd = Newport_1918c(

            #LIBNAME=r'C:\Program Files\Newport\Newport USB Driver\Bin\usbdll.dll', product_id=0xCEC7)

        selected_option=self.combo_wavelength.currentText()

        if selected_option=="532nm":

            wavelength=532

        elif selected_option=="740nm":

            wavelength=740

        elif selected_option=="685nm":

            wavelength=685

        elif selected_option=="other":

            wavelength=self.textbox_wavelength.text()

        while True:

            #nd.write("PM:channel 2")

            [actualwavelength, power, std_power] = nd.read_buffer(wavelength,10,1)

            print(f"Current power: {power}")



            if abs(power - target) <= tolerance:

                print("Target power reached.")

                break

            elif abs(power - target) >= tolerance*2:

                pulse_count = 10  # 出力するパルスの数

                self.rotate_ND_clock(pulse_count)

                time.sleep(0.1)

            elif power< target:

                pulse_count=2

                self.rotate_ND_counter_clock(pulse_count)

                time.sleep(0.1)

            else:

                pulse_count=2

                self.rotate_ND_clock(pulse_count)

                time.sleep(0.1)   

        self.exsert_powermeter()

        time.sleep(10)            

        # リアルタイム更新を再開

        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()

    #固定されているpowermeter(A)の読み取り値と対物前のpowermeter(B)の値を対応付ける関数

    def calibration(self):

        # リアルタイム更新を停止

        if hasattr(self, 'update_figure_thread') and self.update_figure_thread.isRunning():

            self.update_figure_thread.stop()

            self.update_figure_thread.wait()



        if hasattr(self, 'update_wavelength_thread') and self.update_wavelength_thread.isRunning():

            self.update_wavelength_thread.stop()

            self.update_wavelength_thread.wait()



        powlist_A=[]

        powlist_B=[]

        #nd = Newport_1918c(

            #LIBNAME=r'C:\Program Files\Newport\Newport USB Driver\Bin\usbdll.dll', product_id=0xCEC7)

        i=0

        selected_option=self.combo_wavelength.currentText()

        if selected_option=="532nm":

            wavelength=532

        elif selected_option=="740nm":

            wavelength=740

        elif selected_option=="685nm":

            wavelength=685

        elif selected_option=="other":

            wavelength=self.textbox_wavelength.text()

        while i<=40:

            #nd.write("PM:channel 1")

            time.sleep(0.01)

            [actualwavelength, mean_power1, std_power] = nd.read_buffer(wavelength,10,1)

            powlist_A.append(mean_power1)

            #nd.write("PM:channel 2")

            time.sleep(0.01)

            [actualwavelength, mean_power2, std_power] = nd.read_buffer(wavelength,10,1)

            powlist_B.append(mean_power2)

            pulse_count=5

            self.rotate_ND_clock(pulse_count)

            i=i+1

            time.sleep(0.1)

        print(powlist_A,powlist_B)



        coefficients = np.polyfit(powlist_B, powlist_A, 3)

        poly_func = np.poly1d(coefficients)

        x=np.arange(0,0.0025,0.00001)



        plt.plot(powlist_B,powlist_A,"o")

        plt.plot(x,poly_func(x))

        plt.savefig("calibration.png")







        # ファイル名を指定

        file_name = 'calibration.txt'



        with open(file_name, 'w') as file:

            for item1, item2 in zip(powlist_A, powlist_B):

                file.write(f"{item1}\t{item2}\n")





        self.update_figure_thread = UpdateFigureThread()

        self.update_figure_thread.data_updated.connect(self.update_figure)

        self.update_figure_thread.start()

    

    def flip_powermeter(self):

        # デバイスファインダーを開く

        with nidaqmx.Task() as task:

            # アナログ出力チャンネルを追加

            task.ao_channels.add_ao_voltage_chan('Dev1/ao1', min_val=0, max_val=2)



            # 初期電圧を設定（2V）

            task.write(2)



            # ユーザーがボタンを押すまで待つ（ここでは仮にinput関数を使用）

            #input("Press Enter to change the voltage to 0V...")

            



            # 電圧を0Vに変更

            task.write(0)



    def exsert_powermeter(self):

        rm = pyvisa.ResourceManager() #インスタンス生成

        #ls_visa = rm.list_resources() #PCに接続された機器のVISAリソース名取得

        inst = rm.open_resource('GPIB0::12::INSTR')

        pulse=2075681

        command="A:2-P"+str(pulse)

        print(inst.query(command))

        print(inst.query('G:'))

        inst.close()

        rm.close()



if __name__ == '__main__':

    app = QApplication(sys.argv)

    ew = ExampleWidget()

    sys.exit(app.exec_())

