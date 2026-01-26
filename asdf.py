import tkinter.filedialog
import numpy as np
import pandas as pd
from os import listdir
from os.path import isfile, isdir, join

fd = 'C:/Users/2021600/Desktop/SPAD/20260119/'

filepath = tkinter.filedialog.askdirectory(initialdir=f"{fd}/")

read_data = np.array([], dtype=np.float64)


onlyfiles = [f for f in listdir(filepath) if isfile(join(filepath, f))]

for file_now in onlyfiles:

    read_data_now = np.array(pd.read_csv(f"{filepath}/{file_now}", header=1))

    if not read_data.any():
        read_data = read_data_now[np.newaxis, :]
        continue

    read_data = np.append(read_data, read_data_now[np.newaxis, :], axis=0)

data = read_data.copy()
data.fill(0)
data[0] = read_data[0]
data[1:4] = read_data[5:]
data[4:] = read_data[1:5]

sigma_y = np.median(np.std(data, axis=1), axis=-1)
mean_y = np.median(np.mean(data, axis=1), axis=-1)

d = {'mean': mean_y, 'sigma': sigma_y}
df = pd.DataFrame(d)
df.to_clipboard(excel=True)

asdf = 1
