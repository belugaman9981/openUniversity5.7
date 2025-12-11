import requests
import datetime
from ftp import MyFtp
import pandas as pd


def getAttendance(url, params=None):
    response = requests.get(url=url, params=params)
    response.encoding = 'UTF-8'

    return response.json()['rows']
    
    
    
def preprocessAttendance(rows):
    sorted(rows, key=lambda row: (row['time'], row['person_name']), reverse=False)
    
    standard_noon  = datetime.datetime.strptime("12:00:00", "%H:%M:%S").time()
    standard_morn  = datetime.datetime.strptime("10:00:00", "%H:%M:%S").time()
    standard_after = datetime.datetime.strptime("17:00:00", "%H:%M:%S").time()
    
    ftp = MyFtp('192.168.8.251')
    ftp.login('ftpuser', 'cdza123456')
    
    datas = []
    
    for row in rows:

        dt   = datetime.datetime.strptime(row['time'], '%Y-%m-%dT%H:%M:%S.%fZ') + datetime.timedelta(hours=8)
        date = dt.date()
        time = dt.time()

        name = row['person_name']
        
        
        flag   = '上午' if standard_noon > time else '下午'
        status = '上班正常' if standard_morn >= time \
            else '上班迟到' if standard_noon  > time\
            else '下班早退' if standard_after > time\
            else '下班正常'
            
        
        capture_img = ftp.get_pic_ftp(row['capture_img_url'])
        person_img  = ftp.get_pic_ftp(row['person_img_url'])
            
        datas.append(
            date.strftime('%Y-%m-%d'), name, flag, time.strftime('%H:%M:%S'), status, capture_img, person_img)
       
    
    return datas     
                    

def processAttendance(datas):
    print(datas)
    df = pd.DataFrame(datas, columns=['日期', '姓名', '上午/下午', '打卡时间', '状态', '打卡现场图', '往事'])
    gdf = df.groupby(['日期', '姓名', '上午/下午'])
    
    for (k1, k2, k3), group in gdf:
        if k3 == '上午':
            df = df.drop(group[1:].index)
        elif k3 == '下午':
            df = df.drop(group[:-1].index)
        
    print(df['日期', '姓名', '上午/下午', '打卡时间', '状态'])
    
    writer = pd.ExcelWriter('attendance.xlsx')
    df.to_excel(writer, '考勤', index=False)
    sheet = writer.book.get_worksheet_by_name('考勤')
    sheet.insert_image('H2', 
                       filename='res_pic_dir\scene_20211027_10_27_11_33_48_2107.jpg')
    writer.save()
    writer.close()
    
    
if __name__ == '__main__':
    url = "http://192.168.8.250:8000/api/alarm"
    paramas = {
        "pageIndex":1,
        "pageSize":100
    }
    
    rows = getAttendance(url=url, params=paramas)
    datas = preprocessAttendance(rows)
    print(datas)
    