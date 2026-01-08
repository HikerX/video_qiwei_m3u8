#!/usr/bin/python3

'''
七味网 视频网站，免费+灰色广告
地址发布
https://www.qn63.com/
永久地址：
https://www.qmp4.com (需科学上网)
亚太线路
https://www.pknull.com
https://www.qwmkv.com/
https://www.qwfilm.com/

脚本用于某一季的的视频m3u8格式播放源，并按不同片源，保存到一个剧集名称命名的表格文件。
将剧集剧情介绍页面的地址链接作为参数传入。
例如  “https://www.pknull.com/mv/155086.html”
格式如下：
"python3 this_script.py  intro_url"
'''

import requests
from bs4 import BeautifulSoup;
import re;
import sys;
from datetime import datetime;
from urllib.parse import urljoin;
import openpyxl; # excel
 

headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) \
	AppleWebKit/537.36 (KHTML, like Gecko) Chrome/141.0.7390.55 Safari/537.36"}

#PianYuan 片源
def look_for_source(intro_url):	
	global url_file_name;
	#11 https://www.pknull.com/py/155086.html
	res = requests.get(intro_url, headers)
	res.raise_for_status() # check HTTP status code
	
	#set encoding, (防止中文乱码)
	res.encoding=res.apparent_encoding;
	soup = BeautifulSoup(res.text, "html.parser")
	
	#片名
	series_name = soup.find("div", class_="main-ui-meta"
    ).find("h1").get_text(strip=True);
	#find(name , attrs , recursive , string , **kwargs )
	#所有片源的名称 ，在源页面以 列表 形式呈现
	py_ul_tag = soup.find("ul", class_="py-tabs")	
	py_name_list = [li.get_text(strip=True) for li in py_ul_tag.find_all("li")];
	for py_name in py_name_list:
		print(f"\"{py_name}\"")
		#py_li_soup = BeautifulSoup(py_li, "html.parser")		
		#print(py_li_soup.li.string)
	
	#<ul class="player ckp gdt bf-w"  >
	kanpian_url_tags = soup.find_all("ul", class_="player ckp gdt bf-w")
	#<li><a href="/py/155086-8-1.html" target="_blank">第01集</a></li>
	py_episode_list = [];
	
	#二维数组，先区分不同片源，再区分集数
	#[[ ep_name, page_url, m3u8_url ],...]
	for idx, ul in enumerate(kanpian_url_tags, start=1):		
		py_episode_list.append( [ [li.get_text(strip=True), urljoin( \
		intro_url, li.a["href"] ) ] for li in ul.find_all("li")]);

	return series_name, py_name_list, py_episode_list;	
	
	
episodes_list=[];
url_file_name="";
def look_for_m3u8(episode_url):	
	global url_file_name;
	res = requests.get (episode_url, headers)

	html = res.text;	
	res.raise_for_status();
	
	#"https:\/\/vip.dytt-cine.com\/20250515\/20036_a0e60a13\/index.m3u8"
	return  re.search( r"https:[^\"]+\.m3u8", html)\
	.group().replace('\\', '');

	
def save_to_xlsx(filename, title_list, data_list):
	#打开一个工作簿
	wb = openpyxl.Workbook();
	
	for idx, title in enumerate(title_list, start=0):
	
		#选择工作表
		#ws = wb.active;
		ws = wb.create_sheet( title, idx)
		#ws.title = title;
		
		#写入表头
		headers = ["集数", "页面链接", "媒体链接","看过"]
		ws.append(headers);
		
		#写入数据
		data = data_list[idx]
		for row in data:
			ws.append(row);
		
	#保存
	wb.save(filename);
	

def main() -> int:
	#print(sys.argv)
	# series intro page url
	series_intro_url=sys.argv[1];	
	#恶搞之家 第十一季(2012) 	
	series_name, py_name_list,py_episode_list = look_for_source(series_intro_url);

	for idx, py_ep_list in enumerate(py_episode_list, start=0):		
		print(py_name_list[idx]);
		for ep in py_ep_list:			
			ep.append(look_for_m3u8(ep[1]));		
			print(ep)
	
	now_str = datetime.now(  ).__format__("%Y%m%d%H%M%S")
	save_to_xlsx(f"{series_name}_{now_str}.xlsx", py_name_list, py_episode_list)	
	return 0;


#print(__name__)
if __name__ == "__main__":
	sys.exit(main());
