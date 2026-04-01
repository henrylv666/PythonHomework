import json
import os
import sys
from datetime import datetime

import pymysql
import pandas as pd


# 1. 读取配置文件
def load_db_config(config_path):
    if not os.path.exists(config_path):
        print(f"[错误] 配置文件不存在: {config_path}")
        sys.exit(1)

    try:
        with open(config_path, "r", encoding="utf-8") as f:
            config = json.load(f)
    except json.JSONDecodeError as e:
        print(f"[错误] 配置文件不是合法的 JSON 格式: {e}")
        sys.exit(1)

    # 按你提供的字段名读取
    try:
        host = config["host"]
        port = int(config["port"])
        user = config["username"]
        password = config["passward"]  # 注意：字段名是 passward（你给的拼写）
    except KeyError as e:
        print(f"[错误] 配置文件缺少字段: {e}")
        print("请确认包含字段: host, port, username, passward")
        sys.exit(1)

    return {
        "host": host,
        "port": port,
        "user": user,
        "password": password,
        "database": "homework_db",
        "charset": "utf8mb4",
    }


# 2. 尝试连接数据库，并打印 debug 信息
def connect_db(db_config):
    try:
        print("[信息] 正在尝试连接数据库...")
        conn = pymysql.connect(
            host=db_config["host"],
            port=db_config["port"],
            user=db_config["user"],
            password=db_config["password"],
            database=db_config["database"],
            charset=db_config["charset"],
        )
        print("[成功] 数据库连接成功！")
        return conn
    except pymysql.err.OperationalError as e:
        print("[错误] 数据库连接失败（OperationalError）：", e)
        print("可能原因：")
        print("1）host/port 填写错误或数据库未启动；")
        print("2）账号或密码错误；")
        print("3）当前 IP 未被数据库服务器允许访问。")
        sys.exit(1)
    except Exception as e:
        print("[错误] 数据库连接出现未知错误：", e)
        sys.exit(1)


# 3. 执行统计查询
def query_hero_winrate(conn):
    sql = """
    SELECT
        h.hero_id,
        h.hero_name,
        h.role,
        h.attack_type,
        COUNT(br.record_id) AS total_games,
        SUM(CASE WHEN br.is_win = 1 THEN 1 ELSE 0 END) AS win_games,
        ROUND(
            CASE 
                WHEN COUNT(br.record_id) = 0 THEN 0
                ELSE SUM(CASE WHEN br.is_win = 1 THEN 1 ELSE 0 END) 
                     / COUNT(br.record_id) * 100
            END,
            1
        ) AS win_rate_percent
    FROM hero AS h
    LEFT JOIN battle_record AS br
        ON h.hero_id = br.hero_id
    GROUP BY
        h.hero_id, h.hero_name, h.role, h.attack_type;
    """

    try:
        df = pd.read_sql(sql, conn)
        return df
    except Exception as e:
        print("[错误] 执行 SQL 查询失败：", e)
        print("请检查：")
        print("1）表名和字段名是否与实际数据库一致；")
        print("2）数据库中是否存在 homework_db 库和对应表；")
        sys.exit(1)


def main():
    # 配置文件路径
    config_path = r"D:\PythonStudy\NewBieGoGoGoAIAgent005\venv\leap_config.jason"

    # 1. 读取配置
    db_config = load_db_config(config_path)

    # 2. 连接数据库
    conn = connect_db(db_config)

    try:
        # 3. 查询并计算每个英雄胜率
        df = query_hero_winrate(conn)

        # 4. 筛选总场次 >= 30 的英雄，并按胜率排序
        df_filtered = df[df["total_games"] >= 30].copy()
        df_filtered.sort_values(by="win_rate_percent", ascending=False, inplace=True)

        # 5. 导出为 hero_winrate.xlsx
        output_file = "hero_winrate.xlsx"
        try:
            df_filtered.to_excel(output_file, index=False)
            print(f"[成功] 结果已导出为: {output_file}")
        except Exception as e:
            print("[错误] 导出 Excel 失败：", e)
            print("请确认当前目录有写入权限，且文件未被占用。")

        # 6. 在终端打印统计摘要（基于筛选后的数据）
        total_heroes = len(df_filtered)
        avg_winrate = df_filtered["win_rate_percent"].mean() if total_heroes > 0 else 0

        if total_heroes > 0:
            best_row = df_filtered.iloc[0]
            best_hero_name = best_row["hero_name"]
            best_hero_rate = best_row["win_rate_percent"]
        else:
            best_hero_name = "无"
            best_hero_rate = 0

        print("\n====== 统计摘要（总场次 >= 30 的英雄）======")
        print(f"总英雄数：{total_heroes}")
        print(f"平均胜率：{avg_winrate:.1f}%")
        print(f"胜率最高的英雄：{best_hero_name}（{best_hero_rate:.1f}%）")
        print("=======================================")

    finally:
        conn.close()
        print("[信息] 数据库连接已关闭。")


if __name__ == "__main__":
    main()