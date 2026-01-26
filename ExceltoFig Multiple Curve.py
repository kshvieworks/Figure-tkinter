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

# legendinfo = [f"LL6", f"LL10", f"LL12", f"HS6", f"HS10", f"HS12"]
# legendinfo = ["Time Response"]
# legendinfo = ["$\\sigma_{Total}$", "$\\sigma_{Outlier Removed}$", "$\\sigma_{Frame Noise Removed}$"]
# legendinfo = ['$\\sigma_{y, Temporal Noise}$', '$\\sigma_{y, Dark Noise}$']
# legendinfo = ['$\\sigma_{y, DarkCurrent}$ $+ 3\\tau}$', '$\\sigma_{y, Image}$']
# legendinfo = [f"Vieworks PIN Photodiode", f"Dongwoo FineChem OPD"]
# legendinfo = ["Transmittance of Silicon"]
# legendinfo = ["Time Response @ V = -2V"]
# legendinfo = ["0.2 FPS", "0.5 FPS", "1 FPS", "2 FPS", "5 FPS"]
# legendinfo = [f'360$\\mu$Gy/s', f'240$\\mu$Gy/s', f'120$\\mu$Gy/s', f'60$\\mu$Gy/s']
# legendinfo = [f'Type II-2']
# legendinfo = [f'Photodiode', f'Image Sensor']
# legendinfo = [f'Raw data', f'Spatial Outlier Removed']
# legendinfo = [f'Outlier Removed', f'Frame Noise Cancellation']
# legendinfo = ["V$_{EXT}$ = -25V","V$_{EXT}$ = -20V", "V$_{EXT}$ = -15V", "V$_{EXT}$ = -10V", "V$_{EXT}$ = -5V"]
# legendinfo = ["V$_{EXT}$ = -15V, FPS = 50, K$_a$ = 240$\mu$Gy"]
# legendinfo = ["Photodiode #1", "Photodiode #2", "Image Sensor #1", "Image Sensor #2"]
# legendinfo = ["X-Ray Source", "DRZ Plus", "Cs$_5$Cu$_3$Cl$_6$I$_2$ (20 wt%, 200$\mu$m)", "Cs$_5$Cu$_3$Cl$_6$I$_2$ (66 wt%, 1480$\mu$m)","Cs$_5$Cu$_3$Cl$_6$I$_2$ (80 wt%, 480$\mu$m)"]
# legendinfo = ["X-Ray Source", "a-Se", "MAPbI3 (80 wt%)", "MAPbI3 (40 wt%)", "TMCM-CdCl$_3$ (80 wt%)", "TMCM-CdCl$_3$ (40 wt%)"]
# legendinfo = ["X-Ray Source", "DRZ Plus", "CsPbBr$_3$ (250$\mu$m)", "CsPbBr$_3$ (150$\mu$m)"]
# legendinfo = ["PbS", "a-Se", "HgI$_2$", "CsPbBr$_3$", "HgI$_2$", "CsPbBr$_3$"]
# legendinfo = ["PbS Quantum Dot (1550, OA)"]
# legendinfo = ["Sinc Function (200$\mu$m)", "Horizontal", "Vertical"]
# legendinfo = ["Under Dark", "Under Illumination"]
# legendinfo = ["Area RoI", "Point RoI"]
# legendinfo = ["V$_{EXT}$ = -55V", "V$_{EXT}$ = -45V", "V$_{EXT}$ = -35V", "V$_{EXT}$ = -25V", "V$_{EXT}$ = -15V"]
# legendinfo = ["Dark Current Density", "External Quantum Efficiency"]
# legendinfo = ["KIST (PbS QD 1300nm)", 'Quantum Solutions (PbS QD 1450nm)']
# legendinfo = ["w/o Beam Steering", "w/ Beam Steering"]
# legendinfo = ["PbS QD @ SWIR", "PbS QD @ Mammography"]
# legendinfo = ["with Metasurface", "Without Metasurface"]
# legendinfo = ["Hecht's Equation"]

legendinfo = ['V$_D$ = 20.6V', 'V$_D$ = 20.7V', 'V$_D$ = 20.8V', 'V$_D$ = 20.9V', 'V$_D$ = 21.0V', 'V$_D$ = 21.1V',
              'V$_D$ = 21.2V', 'V$_D$ = 21.3V', 'V$_D$ = 21.4V', 'V$_D$ = 21.5V']

# legendinfo = ['Histogram @ V = 21V']
# legendinfo = ['Histogram @ V = 21V']

# legendinfo = ["SWIR (1300nm, 542nW/cm$^2$)", "X-Ray (28keV, 40mA, 227$\mu$Gy)"]
# legendinfo = ["V$_{EXT}$ = -10V","V$_{EXT}$ = -15V", "V$_{EXT}$ = -20V", "V$_{EXT}$ = -25V"]

# legendinfo = ["$\lambda$ = 980nm", "$\lambda$ = 1300nm", "$\lambda$ = 1550nm"]
# legendinfo = ["Photodiode (V$_{EXT}$ = -2.00V)", 'Image Sensor (V$_{EXT}$ = -0.25V)']
# legendinfo = ["T = Room Temperature"]
# legendinfo = ["T = 30$\degree$C", "T = 20$\degree$C", "T = 10$\degree$C", "T = 0$\degree$C", "T = -10$\degree$C"]
# legendinfo = ["T = 50$\degree$C", "T = 25$\degree$C", "T = 0$\degree$C", "T = -20$\degree$C"]
# legendinfo = [f"{chr(0x245F+1)}. 25$\degree$C", f"{chr(0x245F+5)}. 25$\degree$C"]
# legendinfo = ['Sl Transmittance','$\\eta_{EQE}$', 'Si Transmittance $\\times$ $\\eta_{EQE}$']
# legendinfo = ["DRZ-Plus", "CsPbBr$_3$", "Cs$_5$Cu$_3$Cl$_6$I$_2$"]

# legendinfo = ["80mA", "40mA", '20mA', '10mA']
# legendinfo = ["V$_{COM}$ = 0V", "V$_{COM}$ = -1.6V"]
# legendinfo = ["Silicon Raman Spectrum using 532nm Laser"]
# legendinfo = [r'$\dfrac{Entire}{Strip}$']
legenditer = iter(legendinfo)
# colorstyle = plt.cm.bwr
colorstyle = plt.cm.gist_rainbow
alphavalue = 0.6

fd = pathlib.Path(__file__).parent.resolve()
tkfont = {'Font': 'Calibri', 'FontSize': 10}
tickfontstyle = {'Font': 'Calibri', 'FontSize': 18}
fontstyle = {'Font': 'Calibri', 'FontSize': 24}
DefaultInfos = {'Title': 'Title', 'xAxisTitle': 'x-Axis Title', 'yAxisTitle': 'y-Axis Title',
                'xLim': (0, 1), 'yLim': (0, 1), 'MajorTickX': 1, 'MajorTickY': 1}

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

        self.InputInfoFrame = LabelFrame(self.window, width=fw, height=fh, text="Plot 속성", font=(f"{fontstyle['Font']} {fontstyle['FontSize']}"))
        self.InputInfoFrame.grid(column=0, row=0, padx=10, pady=10)

        self.OutputFrame = LabelFrame(self.window, width=fw, height=fh, text="Figure Property Preview", font=(f"{fontstyle['Font']} {fontstyle['FontSize']}"))
        self.OutputFrame.grid(column=1, row=0, padx=10, pady=10)

        self.OutputPlotFrame = Frame(self.OutputFrame, bg='white', width=100*fs[0], height=95*fs[1])
        self.OutputPlotFrame.grid(column=0, row=0, columnspan=3, padx=10, pady=10)

        TitleLable = Label(self.InputInfoFrame, width=14, height=2, text="Title", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        TitleLable.grid(row=0, column=0, padx=2, pady=2)
        xAxisLable = Label(self.InputInfoFrame, width=14, height=2, text="x-Axis Title ", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        xAxisLable.grid(row=1, column=0, padx=2, pady=2)
        yAxisLable = Label(self.InputInfoFrame, width=14, height=2, text="y-Axis Title", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        yAxisLable.grid(row=2, column=0, padx=2, pady=2)
        xLimLable = Label(self.InputInfoFrame, width=14, height=2, text="xLim", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        xLimLable.grid(row=3, column=0, padx=2, pady=2)
        yLimLable = Label(self.InputInfoFrame, width=14, height=2, text="yLim", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        yLimLable.grid(row=4, column=0, padx=2, pady=2)
        MajorTickLable = Label(self.InputInfoFrame, width=14, height=2, text="MajorTick X Y", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        MajorTickLable.grid(row=5, column=0, padx=2, pady=2)
        ApplyInfo = Button(self.InputInfoFrame, width=14, height=2, text="Apply", relief="raised", font=(f"{tkfont['Font']} {tkfont['FontSize']}"), command=self.Applyinfo)
        ApplyInfo.grid(row=6, column=0, columnspan=3, padx=2, pady=2)

        self.TitleEntry = Entry(self.InputInfoFrame, width=20, relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.TitleEntry.grid(row=0, column=1, columnspan=2, padx=2, pady=2)
        self.TitleEntry.insert(0, DefaultInfos['Title'])

        self.xAxisEntry = Entry(self.InputInfoFrame, width=20, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.xAxisEntry.grid(row=1, column=1, columnspan=2, padx=2, pady=2)
        self.xAxisEntry.insert(0, DefaultInfos['xAxisTitle'])

        self.yAxisEntry = Entry(self.InputInfoFrame, width=20, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.yAxisEntry.grid(row=2, column=1, columnspan=2, padx=2, pady=2)
        self.yAxisEntry.insert(0, DefaultInfos['yAxisTitle'])

        self.xLimEntryDN = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.xLimEntryDN.grid(row=3, column=1, padx=2, pady=2)
        self.xLimEntryDN.insert(0, DefaultInfos['xLim'][0])

        self.xLimEntryUP = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.xLimEntryUP.grid(row=3, column=2, padx=2, pady=2)
        self.xLimEntryUP.insert(0, DefaultInfos['xLim'][1])

        self.yLimEntryDN = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.yLimEntryDN.grid(row=4, column=1, padx=2, pady=2)
        self.yLimEntryDN.insert(0, DefaultInfos['yLim'][0])

        self.yLimEntryUP = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.yLimEntryUP.grid(row=4, column=2, padx=2, pady=2)
        self.yLimEntryUP.insert(0, DefaultInfos['yLim'][1])

        self.MajorTickEntryX = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.MajorTickEntryX.grid(row=5, column=1, padx=2, pady=2)
        self.MajorTickEntryX.insert(0, DefaultInfos['MajorTickX'])

        self.MajorTickEntryY = Entry(self.InputInfoFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.MajorTickEntryY.grid(row=5, column=2, padx=2, pady=2)
        self.MajorTickEntryY.insert(0, DefaultInfos['MajorTickY'])

        DrawClipboard = Button(self.OutputFrame, width=20, height=2, text="Clipboard to Figure", relief="raised", font=(f"{tkfont['Font']} {tkfont['FontSize']}"), command=self.DrawCurve)
        DrawClipboard.grid(row=1, column=0, rowspan=2, padx=2, pady=2)

        NewFigure = Button(self.OutputFrame, width=20, height=2, text="New Figure", relief="raised", font=(f"{tkfont['Font']} {tkfont['FontSize']}"), command=self.NewFig)
        NewFigure.grid(row=1, column=1, rowspan=2, padx=2, pady=2)

        self.FaceColorXVal = Entry(self.OutputFrame, width=8, textvariable="", relief="ridge", font=(f"{tkfont['Font']} {tkfont['FontSize']}"))
        self.FaceColorXVal.grid(row=1, column=2, padx=1, pady=1)
        self.FaceColorXVal.insert(0, 0)

        PaintFaceColor = Button(self.OutputFrame, width=8, text="Paint", relief="raised", font=(f"{tkfont['Font']} {tkfont['FontSize']}"), command=self.PaintFace)
        PaintFaceColor.grid(row=2, column=2, padx=1, pady=1)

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
        DefaultInfos['xLim'] = (float(self.xLimEntryDN.get()), float(self.xLimEntryUP.get()))
        DefaultInfos['yLim'] = (float(self.yLimEntryDN.get()), float(self.yLimEntryUP.get()))
        DefaultInfos['MajorTickX'] = float(self.MajorTickEntryX.get())
        DefaultInfos['MajorTickY'] = float(self.MajorTickEntryY.get())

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

        ax.grid(True)
        ax.tick_params(axis='x', labelsize=tickfontstyle['FontSize'])
        ax.tick_params(axis='y', labelsize=tickfontstyle['FontSize'])
        plt.tight_layout()
        self.forceAspect(ax)

    def DrawCurve(self):

        data = self.ReadClipboard()
        c = next(self.color)

        # self.drawax.plot(data[0], data[1], c=c, alpha=alphavalue, marker='o', linestyle='dotted')
        # if (c[0] == 0 and c[2] == 1) or c[2] == 0.16:
        #     return
        # self.drawax.plot(data[0], data[1], c = c, alpha=alphavalue, marker='o')

        # self.drawax.plot(data[0], data[1], c=c, alpha=alphavalue)
        self.drawax.plot(data[0], data[1], c=c, alpha=alphavalue, marker = 'o')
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
        self.drawax.legend(legendinfo[:], loc='best', fontsize=20)
        plt.pause(0.001)

    def NewFig(self):
        self.color = iter(colorstyle(np.linspace(1, 0, legendinfo.__len__())))
        fig, self.drawax = plt.subplots(figsize=(fs[0], fs[1]))
        self.FigureOptionSetting(self.drawax)
        self.forceAspect(self.drawax)
        # self.data1 = np.array([])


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