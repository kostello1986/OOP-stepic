import time
import openpyxl
import os
from openpyxl import Workbook
#path = "C:\\Users\\1\\PycharmProjects\script ul\\vse ul"
path=os.path.abspath(os.getcwd())
#path=os.path.dirname(os.path.abspath('\\script ul\\vse ul'))
dirs = os.listdir(path)
#print(dirs)
#print(path)
path=os.chdir('1')
dirs = os.listdir(path)
#print(dirs)
print()
print("Автор скрипта: Мулярчук К.С.")
print()
print("Обнаружено-", len(dirs), "УЛ")
print()
w=len(dirs)
g=[]
def proc(dirs, c=1):
 #   c = 1
    for i in dirs:
        print(c, i)
        c += 1
        try:
            z=openpyxl.open(i,read_only=False)
           # dirs.remove(i)
            sheet=z.active
            p = "Обозначение ТП"
            d = "Обозначение документа"
            y = "-"
            r="2"
        #  sheet["E3"] = "hello"  # работает
            sheet["E3"] = p  # работает
            sheet["P4"] = d  # работает
            sheet["G59"] = y  # работает
            sheet["AH59"] = r  # НЕработает
            z.save(i)
            #z.close()
            print(f" Файл {c-1} {i} отработан!!!")
            print(f"-----отработано {c-1} из {w}-----")
            print()
        except:
            g.append(i)
            time.sleep(1)
            print('Произошла ошибка, возможно форма несоответствует или открыта вторая страница УЛ')
            print(f"Файл {c-1} {i} не обработан! Ошибка!!!")
            print(f"-----отработано {c - 1} из {w}-----")
            print()
            #dirs.remove(i)
        finally:

            dirs.remove(i)
            proc(dirs, c)

proc(dirs)
print("Программа завершила работу!!!")
if g:
    print(f" Файлы {g} не обработаны!!!")
    print("    Форма несоответствует или была открыта вторая страница файла!!!")
time.sleep(500)