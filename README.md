# 数据库导出工具

## 依赖环境
* python 3.10


## 运行步骤

* 安装依赖环境
```shell
pip install -r requirements.txt
```
* 修改数据库配置
```
if __name__ == "__main__":
    export_database_to_excel(
        host="127.0.0.1",
        port=4000,
        user="root",
        password="",
        database="bastion-zts",
        output_file="bastion-zts.xlsx"
    )
```
* 执行命令导出文件
```shell
python main.py
```