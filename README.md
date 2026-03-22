## wisdom视频筛选器
# 1.安装第三方库:  
pip install fastapi uvicorn openpyxl Jinja2
# 2.修改类别json:  
```
按照
[
  {
    "value": "A类",
    "label": "A类: 描述A类的详细信息。",
    "children": [
      {
        "value": "a1",
        "label": "A类-1: 描述A类-1的详细信息。"
      },
      {
        "value": "a2",
        "label": "A类-2: 描述A类-2的详细信息。"
      }
    ]
  },
  {
    "value": "B类",
    "label": "B类: 描述B类的详细信息。",
    "children": [
      {
        "value": "b1",
        "label": "B类-1: 描述B类-1的详细信息。"
      },
      {
        "value": "b2",
        "label": "B类-2: 描述B类-2的详细信息。"
      }
    ]
  }
]

```  

# 3.修改main.py对应配置  
VIDEO_DIR = r"./videos"         # 把视频导入到这个目录里面就行，别改  
DB_FILE = "dbs/test1.db"        # 可以改,但db文件切勿随意删除，否则会丢失已分类数据（可指定）  
PROGRESS_FILE = "category.json" # 分类json（可改里面内容）  
JSON_DIR = "json"               # 分类定义目录，别改  
EXPORT_DIR = "exports"          # 导出excel目录，别改  
EXPORT_FILE = os.path.join(EXPORT_DIR, "videos.xlsx") #  导出文件名字，可以改  


# 3.运行  
python main.py
# 4.浏览器打开  
http://127.0.0.1:8000

