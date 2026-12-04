import csv

csvFileName = "重量表_3.0.0.csv"
csvFile = open(csvFileName, "r", encoding="utf8", errors="", newline="" )

f = csv.reader(csvFile, delimiter=",", doublequote=True, lineterminator="\r\n", quotechar='"', skipinitialspace=True)
header = next(f)
print(header)
for row in f:
    #rowはList
    #row[0]で必要な項目を取得することができる
    print(row)