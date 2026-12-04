import csv
from encodings import utf_8

csvFileName = "重量表_3.0.0.csv"
csvFile = open(csvFileName, "r", encoding="utf8", errors="", newline="" )

f = csv.reader(csvFile, delimiter=",", doublequote=True, lineterminator="\r\n", quotechar='"', skipinitialspace=True)
header = next(f)
print(header)

txtFileName = "htmlTable.txt"
txtFile = open(txtFileName, "a", encoding="utf8")
#<tr><td></td><td></td></tr>
#txtFile.write("")

for row in f:
    #rowはList
    #row[0]で必要な項目を取得することができる
    #print(row)
    x = '<tr><td align="center">' + row[0] + '</td><td align="left">' + row[1] + '</td><td align="center">' + row[2] + '</td><td align="center">' + row[3] + '</td><td align="center">' + row[4] + '</td><td align="center">' + row[5] + "</td></tr>\n"
    txtFile.write(x)

#txtFile.write("")

txtFile.close