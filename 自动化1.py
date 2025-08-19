import openpyxl
import requests
import time
from bs4 import BeautifulSoup

#模拟请求头
headers = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36 Edg/114.0.1823.58',
    'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8,en-GB;q=0.7,en-US;q=0.6',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,image/apng,*/*;q=0.8',
    'Referer': 'https://www.chemsrc.com/',
    'Connection': 'keep-alive',
    'Cache-Control': 'max-age=0',
    'Upgrade-Insecure-Requests': '1'
}
# 1. 读取Excel文件
wb = openpyxl.load_workbook(r"D:\本科教学\实习\大二暑_紫通科技\数据处理\原\data_part_50.xlsx")
sheet = wb["ds"]
print("当前工作表：",sheet.title)

file=open("ans.txt",mode='w')
# 2. 遍历每一行进行查询
for row in range(2, sheet.max_row + 1):  # 第一行是标题
   # time.sleep(1)
    query = sheet.cell(row=row, column=2).value  # 获取查询内容
    if query==None:
        break

    # 3. 网页请求与解析
    response = requests.get(
        f"https://www.chemsrc.com/searchResult/{query}/",
        headers=headers
    )
    if response.status_code!=200:
        print(f"请求失败，状态码：{response.status_code}")
        continue
    soup = BeautifulSoup(response.text, 'html.parser')


    # 4. 提取需要的数据 (根据实际网页结构调整选择器)
    # result = soup.select_one('.result-class').text
    element1=soup.find('a',href=lambda href: href and "/cas/" in href and href.endswith(".html"))
    element = soup.find('a', href=lambda href: href and "/baike/" in href and href.endswith(".html"))
    if element:
        value1=element1.text.strip()
        value=element.text.strip()
        print(value1,':',value)
        line=value1+':'+value+'\n'
        file.write(line)
    else:
        continue
    # 5. 回填到Excel

    if query== value1:
       sheet.cell(row=row, column=5).value = value  # 结果填到5
file.close()
# 6. 保存结果
wb.save('output.xlsx')