import numpy as np
import pandas as pd

import xlsxwriter

import matplotlib as mpl
import matplotlib.pyplot as plt
from matplotlib.ticker import MultipleLocator
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import matplotlib.image as mImage

import tkinter
from tkinter import *
import pathlib
from os.path import isfile, join

legendinfo = [f"1", f"2"]
legenditer = iter(legendinfo)
colorstyle = plt.cm.bwr
# colorstyle = plt.cm.gist_rainbow
alphavalue = 0.6

fd = pathlib.Path(__file__).parent.resolve()
tkfont = {'Font': 'Calibri', 'FontSize': 10}
tickfontstyle = {'Font': 'Calibri', 'FontSize': 18}
fontstyle = {'Font': 'Calibri', 'FontSize': 24}
DefaultInfos = {'Title': 'Title', 'xAxisTitle': 'x-Axis Title', 'yAxisTitle': 'y-Axis Title', 'yAxis2Title': 'y-Axis2 Title',
                'xLim': (0, 1), 'yLim': (0, 1), 'y2Lim': (0, 1), 'MajorTickX': 1, 'MajorTickY': 1, 'MajorTickY2': 1}

fh = 400
fw = fh*2
fs = (fw/200, 0.7*fh/100)

class ClipboardtoFig:
    def __init__(self, window):
        self.window = window
        self.window.title("Clipboard to Figure")
        # self.window.config(background='#FFFFFF')
        self.window.geometry(f"{fw}x{fh}")
        self.window.resizable(False, False)

        self.filepath = ""

        self.__main__()

    def __main__(self):

        self.axistype = BooleanVar()

        self.InputInfoFrame = LabelFrame(self.window, width=fw, height=fh, text="Plot 속성", font=(f"{fontstyle['Font']} {fontstyle['FontSize']}"))
        self.InputInfoFrame.grid(column=0, row=0, padx=10, pady=10)

        self.OutputFrame = LabelFrame(self.window, width=fw, height=fh, text="Figure Property Preview", font=(f"{fontstyle['Font']} {fontstyle['FontSize']}"))
        self.OutputFrame.grid(column=1, row=0, padx=10, pady=10)

        self.OutputPlotFrame = Frame(self.OutputFrame, bg='white', width=100*fs[0], height=95*fs[1])
        self.OutputPlotFrame.grid(column=0, row=0, columnspan=4, padx=10, pady=10)

        TitleLable = Label(self.InputInfoFrame, width=14, height=2, text="Title", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        TitleLable.grid(row=0, column=0, padx=2, pady=2)
        xAxisLable = Label(self.InputInfoFrame, width=14, height=2, text="x-Axis Title ", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        xAxisLable.grid(row=1, column=0, padx=2, pady=2)
        yAxisLable = Label(self.InputInfoFrame, width=14, height=2, text="y-Axis Title", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        yAxisLable.grid(row=2, column=0, padx=2, pady=2)
        yAxis2Lable = Label(self.InputInfoFrame, width=14, height=2, text="y-Axis2 Title", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        yAxis2Lable.grid(row=3, column=0, padx=2, pady=2)

        xLimLable = Label(self.InputInfoFrame, width=14, height=2, text="xLim", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        xLimLable.grid(row=4, column=0, padx=2, pady=2)
        yLimLable = Label(self.InputInfoFrame, width=14, height=2, text="yLim", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        yLimLable.grid(row=5, column=0, padx=2, pady=2)
        y2LimLable = Label(self.InputInfoFrame, width=14, height=2, text="y2Lim", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        y2LimLable.grid(row=6, column=0, padx=2, pady=2)
        MajorTickLable = Label(self.InputInfoFrame, width=14, height=2, text="MajorTick X Y1 Y2", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        MajorTickLable.grid(row=7, column=0, padx=2, pady=2)
        ApplyInfo = Button(self.InputInfoFrame, width=14, height=2, text="Apply", relief="raised", font=(f"{tkfont['Font']} {tkfont['FontSize']}"), command=self.Applyinfo)
        ApplyInfo.grid(row=8, column=0, columnspan=4, padx=2, pady=2)

        self.TitleEntry = Entry(self.InputInfoFrame, width=20, relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.TitleEntry.grid(row=0, column=1, columnspan=3, padx=2, pady=2)
        self.TitleEntry.insert(0, DefaultInfos['Title'])

        self.xAxisEntry = Entry(self.InputInfoFrame, width=20, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.xAxisEntry.grid(row=1, column=1, columnspan=3, padx=2, pady=2)
        self.xAxisEntry.insert(0, DefaultInfos['xAxisTitle'])

        self.yAxisEntry = Entry(self.InputInfoFrame, width=20, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.yAxisEntry.grid(row=2, column=1, columnspan=3, padx=2, pady=2)
        self.yAxisEntry.insert(0, DefaultInfos['yAxisTitle'])

        self.yAxis2Entry = Entry(self.InputInfoFrame, width=20, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.yAxis2Entry.grid(row=3, column=1, columnspan=3, padx=2, pady=2)
        self.yAxis2Entry.insert(0, DefaultInfos['yAxis2Title'])

        self.xLimEntryDN = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.xLimEntryDN.grid(row=4, column=1, padx=2, pady=2)
        self.xLimEntryDN.insert(0, DefaultInfos['xLim'][0])

        self.xLimEntryUP = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.xLimEntryUP.grid(row=4, column=2, columnspan=2, padx=2, pady=2)
        self.xLimEntryUP.insert(0, DefaultInfos['xLim'][1])

        self.yLimEntryDN = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.yLimEntryDN.grid(row=5, column=1, padx=2, pady=2)
        self.yLimEntryDN.insert(0, DefaultInfos['yLim'][0])

        self.yLimEntryUP = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.yLimEntryUP.grid(row=5, column=2, columnspan=2,padx=2, pady=2)
        self.yLimEntryUP.insert(0, DefaultInfos['yLim'][1])

        self.y2LimEntryDN = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.y2LimEntryDN.grid(row=6, column=1, padx=2, pady=2)
        self.y2LimEntryDN.insert(0, DefaultInfos['y2Lim'][0])

        self.y2LimEntryUP = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.y2LimEntryUP.grid(row=6, column=2, columnspan=2,padx=2, pady=2)
        self.y2LimEntryUP.insert(0, DefaultInfos['y2Lim'][1])

        self.MajorTickEntryX = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.MajorTickEntryX.grid(row=7, column=1, padx=2, pady=2)
        self.MajorTickEntryX.insert(0, DefaultInfos['MajorTickX'])

        self.MajorTickEntryY = Entry(self.InputInfoFrame, width=4, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.MajorTickEntryY.grid(row=7, column=2, columnspan=1, padx=2, pady=2)
        self.MajorTickEntryY.insert(0, DefaultInfos['MajorTickY'])

        self.MajorTickEntryY2 = Entry(self.InputInfoFrame, width=4, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.MajorTickEntryY2.grid(row=7, column=3, padx=2, pady=2)
        self.MajorTickEntryY2.insert(0, DefaultInfos['MajorTickY2'])

        DrawClipboard = Button(self.OutputFrame, width=15, height=2, text="Clipboard to Figure", relief="raised", font=(f"{tkfont['Font']} {tkfont['FontSize']}"), command=self.DrawCurve)
        DrawClipboard.grid(row=1, column=0, rowspan=2, padx=2, pady=2)

        NewFigure = Button(self.OutputFrame, width=15, height=2, text="New Figure", relief="raised", font=(f"{tkfont['Font']} {tkfont['FontSize']}"), command=self.NewFig)
        NewFigure.grid(row=1, column=1, rowspan=2, padx=2, pady=2)

        NewAxis = Checkbutton(self.OutputFrame, text="Axis2", variable=self.axistype)
        NewAxis.deselect()
        NewAxis.grid(row=1, column=2, rowspan=2, padx=2, pady=2)

        self.FaceColorXVal = Entry(self.OutputFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.FaceColorXVal.grid(row=1, column=3, padx=1, pady=1)
        self.FaceColorXVal.insert(0, 0)

        PaintFaceColor = Button(self.OutputFrame, width=8, text="Paint", relief="raised", font=(f"{tkfont['Font']} {tkfont['FontSize']}"), command=self.PaintFace)
        PaintFaceColor.grid(row=2, column=3, padx=1, pady=1)

        # SaveFigure = Button(self.OutputFrame, width=14, height=2, text="Save Figure", relief="raised", font=(f"{tkfont['Font']} {tkfont['FontSize']}"), command=self.SaveFigure)
        # SaveFigure.grid(row=1, column=2, padx=2, pady=2)

    def Applyinfo(self):

        self.UpdateInfos()

        if not hasattr(self, 'ax'):
            self.MakeFigure()
            self.NewFig()
            self.color = iter(colorstyle(np.linspace(1, 0, legendinfo.__len__())))

        self.ax.cla()
        self.FigureOptionSetting(self.ax)

    def UpdateInfos(self):
        DefaultInfos['Title'] = self.TitleEntry.get()
        DefaultInfos['xAxisTitle'] = self.xAxisEntry.get()
        DefaultInfos['yAxisTitle'] = self.yAxisEntry.get()
        DefaultInfos['yAxis2Title'] = self.yAxis2Entry.get()
        DefaultInfos['xLim'] = (float(self.xLimEntryDN.get()), float(self.xLimEntryUP.get()))
        DefaultInfos['yLim'] = (float(self.yLimEntryDN.get()), float(self.yLimEntryUP.get()))
        DefaultInfos['y2Lim'] = (float(self.y2LimEntryDN.get()), float(self.y2LimEntryUP.get()))
        DefaultInfos['MajorTickX'] = float(self.MajorTickEntryX.get())
        DefaultInfos['MajorTickY'] = float(self.MajorTickEntryY.get())
        DefaultInfos['MajorTickY2'] = float(self.MajorTickEntryY2.get())

    def MakeFigure(self):
        self.fig, self.ax = plt.subplots(figsize=(fs[0], fs[1]))
        self.output_plt = FigureCanvasTkAgg(self.fig, self.OutputPlotFrame)
        self.output_plt.get_tk_widget().pack(side=LEFT, fill=BOTH, expand=1)
        # self.data1 = np.array([])
        plt.close(self.fig)

    def FigureOptionSetting(self, ax):

        ax.set_title(DefaultInfos['Title'], font=fontstyle['Font'], fontsize=fontstyle['FontSize'])
        ax.set_xlabel(DefaultInfos['xAxisTitle'], font=fontstyle['Font'], fontsize=fontstyle['FontSize'])
        ax.set_ylabel(DefaultInfos['yAxisTitle'], font=fontstyle['Font'], fontsize=fontstyle['FontSize'])
        ax.set_xlim(DefaultInfos['xLim'][0], DefaultInfos['xLim'][1])
        ax.set_ylim(DefaultInfos['yLim'][0], DefaultInfos['yLim'][1])
        ax.xaxis.set_major_locator(MultipleLocator(DefaultInfos['MajorTickX']))
        ax.yaxis.set_major_locator(MultipleLocator(DefaultInfos['MajorTickY']))

        self.drawax2 = ax.twinx()
        self.drawax2.set_ylabel(DefaultInfos['yAxis2Title'], font=fontstyle['Font'], fontsize=fontstyle['FontSize'])
        self.drawax2.set_ylim(DefaultInfos['y2Lim'][0], DefaultInfos['y2Lim'][1])
        # self.drawax2.yaxis.set_major_locator(MultipleLocator(DefaultInfos['MajorTickY2']))
        self.drawax2.tick_params(axis='y', labelsize=tickfontstyle['FontSize'])

        ax.grid(True)
        ax.tick_params(axis='x', labelsize=tickfontstyle['FontSize'])
        ax.tick_params(axis='y', labelsize=tickfontstyle['FontSize'])
        plt.tight_layout()
        # self.forceAspect(ax, 2)
        # self.forceAspect(self.drawax2,2)

    def DrawCurve(self):

        data = self.ReadClipboard()

        if not self.axistype.get():
            c = next(self.color)
            ax = self.drawax

        else:
            c = next(self.color2)
            ax = self.drawax2

        # self.drawax.plot(data[0], data[1], c=c, alpha=alphavalue, marker='o', linestyle='dotted')
        # if (c[0] == 0 and c[2] == 1) or c[2] == 0.16:
        #     return
        # self.drawax.plot(data[0], data[1], c = c, alpha=alphavalue, marker='o')

        ax.plot(data[0], data[1], c=c, marker = 'o', alpha=alphavalue)
        # ax.plot(data[0], data[1], c=c, alpha=alphavalue)
        ax.tick_params(axis='y', labelcolor=c)
        ax.yaxis.label.set_color(c)
        # self.drawax.plot(data[0], data[1], c=c, alpha=alphavalue, marker = 'o')
        # if c[0] == 1:
        #     self.drawax.plot(data[0], data[1], c=c, alpha=alphavalue, marker='o')
        # else:
        # #     self.drawax.plot(data[0], data[1], c=c, alpha=alphavalue, marker='o')
        #     self.drawax.plot(data[0], data[1], c=c, alpha=alphavalue, marker='o', linestyle='dotted')

        # xval = -5
        # if self.data1.size == 0:
        #     yidx = (np.abs(data[0] - xval)).argmin()
        #     np.append(self.data1, data[1][yidx])
        # self.TextatTargetPos(xval, data)

        # self.drawax.legend(legendinfo[:], loc='best', fontsize=tickfontstyle['FontSize'])
        # self.drawax.legend(legendinfo[:], loc='best', fontsize=16)
        plt.pause(0.001)

    def NewFig(self):
        self.color = iter(colorstyle(np.linspace(1, 0, legendinfo.__len__())))
        fig, self.drawax = plt.subplots(figsize=(fs[0], fs[1]))
        self.FigureOptionSetting(self.drawax)

        # self.data1 = np.array([])

        self.color2 = iter(colorstyle(np.linspace(0, 1, legendinfo.__len__())))

    def ReadClipboard(self):

        return pd.read_clipboard(header=None)

    def forceAspect(self, ax, aspect=1):
        xlim = ax.get_xlim()
        ylim = ax.get_ylim()
        ax.set_aspect(abs((xlim[1] - xlim[0]) / (ylim[1] - ylim[0])) / aspect)

    def PaintFace(self):
        x = float(self.FaceColorXVal.get())
        self.drawax.axvspan(x-2, x+2, facecolor='g', alpha=0.2)

    def TextatTargetPos(self, xval, data):
        yidx = (np.abs(data[0]-xval)).argmin()
        TextHere = f"Deviation: {np.abs(100*data[1][yidx]/(self.data1[0] - data[1][yidx]))}"
        self.drawax.text(xval, data[1][yidx], TextHere, fontsize=fontstyle['FontSize'])

    def SaveFigure(self):

        filepath = tkinter.filedialog.asksaveasfilename(initialdir=f"{fd}/",
                                                        title="Save as",
                                                        filetypes=(("png", ".png"),
                                                                   ("all files", "*")))
        filepath = f"{filepath}.png"

        self.fig.savefig(filepath)

if __name__ == '__main__':
    window = Tk()
    ClipboardtoFig(window)
    window.mainloop()