from configparser import ConfigParser
from pathlib import Path

import uqer
from uqer import DataAPI


def load_uqer_token():
    config_path = Path(__file__).resolve().parents[1] / "config" / "init.ini"
    config = ConfigParser()
    if not config.read(config_path, encoding="utf-8"):
        raise RuntimeError(f"无法读取配置文件: {config_path}")

    token = config.get("uqer", "token", fallback="").strip()
    if not token:
        raise RuntimeError(f"配置文件中缺少 uqer.token: {config_path}")
    return token


def main():
    uqer.Client(token=load_uqer_token())
    data = DataAPI.MktFunddAdjGet(
        secID=u"",
        ticker=u"510050",
        beginDate=u"20150901",
        endDate=u"20150901",
        field=u"",
        pandas="1",
    )
    print(data)


if __name__ == "__main__":
    main()
