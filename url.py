from urllib.request import urlopen
file=urlopen("https://www.w3schools.com/")
#print(file.read())

from bs4 import BeautifulSoup
#sp=BeautifulSoup(file)
#print(sp.title)
#print(sp.title.string)
sp=BeautifulSoup(file,"html.parser")
for script in sp("script","style"):
    script.extract()
text=sp.get_text()
lines=(line.strip() for line in text.splitlines())
#print(lines)
#for line1 in lines:
#print(line1)
list_word1=[]
for word in lines:
    for word in lines:
        word=word.split()
        list_word1.extend(word)
#
# print(list_word1)
# Using regular expression to remove symbls and numbers.
list_word2=[]
import re
pattern=re.compile(r'(?<!\S)[A-Za-z]+(?!\S)')
for word in list_word1:
    matchObject=pattern.match(word)
    if(matchObject):
        list_word2.append(matchObject.group().lower())
print(list_word2)
ignore_list=[]

# Populating ignore list from file ignore.txt
with open('ignore.txt','r') as file2:
    data=file2.readlines()
    for line in data:
        for x in line.split():
            ignore_list.append(x.lower())
list_word2.sort()
print(list_word2)
Dict_word={} # blank dictionary for storing word and their frequency
for word in list_word2:
    cnt=list_word2.count(word)
    Dict_word[word]=cnt
print(Dict_word)
for word in ignore_list:
    if word in Dict_word:
        del Dict_word[word]
#print('_' * 50)
#print(Dict_word)
#database coding
#starting database connection
import sqlite3
conn = sqlite3.connect('project.db')
print("open database success")

#Creating a new table
conn.execute("drop table if exists word")
conn.execute('''create table if not exists WORD(WORD TEXT NOT NULL,COUNT INT NOT NULL);''')
print("table created successfully")

#inserting record in table.
for word,count in Dict_word.items():
    count = str(count)
    c = "INSERT INTO WORD VALUES('"+word+"',"+count+");"
    conn.execute(c)
conn.commit()
print("record created successfully")
cur = conn.execute("select* from word")
for row in cur:
    print(row[0],' :',row[1])
conn.close()

#Find the 10 most frequently used words.
A={}
import operator
A=dict(sorted(Dict_word.items(),key=operator.itemgetter(1),reverse=True) [:10])
print(A)

import xlsxwriter
wb = xlsxwriter.Workbook('word.xlsx')
ws = wb.add_worksheet()
ws.set_column('A:A',30)
bold = wb.add_format({'bold': True}) 
ws.write('A1', 'WORDS', bold)
ws.write('B1', 'COUNT', bold)

row = 1
col = 0
#writing the most used words in excel sheet
for word, count in A.items():
    ws.write(row, col,     word)
    ws.write(row, col + 1, count)
    row += 1

#create a new Chart object.
chart = wb.add_chart({'type': 'pie'})

#setting the axis attributes.
chart.set_x_axis({
    'name': 'Words',
    'name_font': {'size': 14, 'bold': True},
    'num_font': {'italic': True},

})
chart.set_y_axis({
    'name': 'frequency',
    'name_font': {'size': 14, 'bold': True},
    'name_font': {'italic': 'True'},
}) 
 
#Configure the cahrt. In simplest case we add one or more data series.
chart.add_series({'values': '=Sheet1!$B$2:$B$11',
                  
                 'categories': '=Sheet1!$A$2:$A$11'}) 
#insert the chart into the worksheet.
ws.insert_chart('D2', chart)
wb.close()     