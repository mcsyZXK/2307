import requests
import xlwt
from bs4 import BeautifulSoup
import numpy as np
import pylab as pl
import matplotlib.pyplot as plt
from matplotlib import ticker
import pandas as pd
import os
import xlrd
# 导入库和模块，方便后续函数的使用

# 将数据爬取和分析定义为类PC
class PC:
    def __init__(self,url):
        self.url = url
    # GETSEND方法是对op.gg特定位置的英雄进行ban率，胜率，登场率的爬取并把得到的三组数据分别存入三个Excel表格中，以便后续分别对三组数据进行分析
    def GETSEND(self):
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/113.0.0.0 Safari/537.36 Edg/113.0.1774.42"
        }
        # https有ssl的传输加密协议所以要改变请求头，模拟浏览器访问，否则无法爬取所需数据
        response = requests.get(self.url, headers=headers)
        html = response.text
        # 使用requests中的get方法获取网页源码
        soup = BeautifulSoup(html, "html.parser")
        all_titles = soup.find_all("td", attrs={"class": "css-1wvfkid exo2f211"})
        all_name = soup.find_all("strong")
        # 对网页进行解析，并找出所有的strong和td标签的数据

        #存入excel文件，并进行表头和列的设置。
        if not os.path.isfile("Data2.xls"):
            workbook = xlwt.Workbook(encoding="utf-8")
            worksheet = workbook.add_sheet("sheet1")
            worksheet.write(0,0,'champion name英雄名')
            worksheet.write(0,1,'ban rate禁用率')
            worksheet.write(0,2,'appearence rate登场率')
            worksheet.write(0,3,'win rate胜率')
        #原数据胜率登场率禁用率三合一使用的是同一标签，用取余分隔数据，c，d，e为计数所需
            for i in range(1,len(all_name)-6):
                worksheet.write(i,0,all_name[i-1].text)
                # strong标签获取的数据会包含网页介绍等内容（英雄名与其使用同一标签），故在循环中规定最后的6项不进行爬取
                # 爬取后将数据存入Excel表格中，完成循环

            c = 0
            for i in range(1, len(all_titles) + 1):
                if i % 3 == 0:
                    c = c + 1
                    worksheet.write(c,1,all_titles[i-1].text)

            d = 0
            for j in range(1, len(all_titles) + 1):
                if j % 3 == 0:
                    d = d + 1
                    worksheet.write(d,2,all_titles[j-2].text)

            e = 0
            for k in range(1,len(all_titles) + 1):
                if k %3==0:
                    e = e + 1
                    worksheet.write(e,3,all_titles[k-3].text)
            # 分别存入Data2，Data3，Data4中
            workbook.save("Data2.xls")
            workbook.save("Data3.xls")
            workbook.save("Data4.xls")



    # 后续的READ1、2、3方法是读取存入在表格中的数据，并放入到柱状图中进行数据可视化操作
    # 由于受图形界面大小所限，故将读取的数据取前十个制成图表
    # 先将传入的数据转成数字，再进行排序（排序是在Excel中进行的）
    def READ1(self):
        #数值百分化及标签字体设置
        plt.rcParams.update({"font.size":16})
        plt.figure(figsize=(20, 8))
        plt.ylim(0.0, 1.1)
        # 设置y轴
        plt.gca().yaxis.set_major_formatter(ticker.PercentFormatter(xmax=1, decimals=1))
        #读取excel数据，iloc函数读取单列数据
        red = pd.read_excel(io='./Data2.xls')
        x = red.iloc[:, 0]
        k = red.iloc[:, 1]
        #replace函数去除原字符串中的％
        # k = k.replace('%','',regex = True)
        # k = k.astype(float)

        # 读取的单列数据进行循环，仅取前十个传入bar方法
        for i in range (10):
            pl.bar(x=x[i], height=k[i], color='yellow', width=0.2)

        pl.xlabel('name', fontsize=24)
        pl.ylabel('ban',  fontsize=24)
        pl.title('ban rate',  fontsize=32)
        #设置轴标签及其大小
        pl.show()
    def READ2(self):
        #数值百分化及标签字体设置
        plt.rcParams.update({"font.size":16})
        plt.figure(figsize=(20, 8))
        plt.ylim(0.0, 1.1)
        plt.gca().yaxis.set_major_formatter(ticker.PercentFormatter(xmax=1, decimals=1))
        #读取excel数据，iloc函数读取单列数据
        red = pd.read_excel(io='./Data3.xls')
        x = red.iloc[:, 0]
        k = red.iloc[:, 2]

        for i in range (10):
            pl.bar(x=x[i], height=k[i], color='yellow', width=0.2)

        pl.xlabel('name',  fontsize=24)
        pl.ylabel('appearance', fontsize=24)
        pl.title('appearance rate',  fontsize=32)
        pl.show()
    def READ3(self):
        #数值百分化及标签字体设置
        plt.rcParams.update({"font.size":16})
        plt.figure(figsize=(20, 8))
        plt.ylim(0.0, 1.1)
        plt.gca().yaxis.set_major_formatter(ticker.PercentFormatter(xmax=1, decimals=1))
        #读取excel数据，iloc函数读取单列数据
        red = pd.read_excel(io='./Data4.xls')
        x = red.iloc[:, 0]
        k = red.iloc[:, 3]

        for i in range (10):
            pl.bar(x=x[i], height=k[i], color='yellow', width=0.2)

        pl.xlabel('name', fontsize=24)
        pl.ylabel('win',  fontsize=24)
        pl.title('win rate',  fontsize=32)
        pl.show()
pc = PC('https://www.op.gg/champions?region=global&tier=platinum_plus&position=top')
#更改网址即可爬取不同位置的数据
pc.GETSEND()
pc.READ1()
pc.READ2()
pc.READ3()
#调用函数