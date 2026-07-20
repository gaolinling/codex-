"""Send a WeCom upstream/downstream text message after converting a custom ID.

Configuration is read from command-line flags or environment variables so that
application secrets are not stored in source control.
"""

from __future__ import annotations

import argparse
import logging
import os
from typing import Optional

import requests


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)


class WeComUpstreamHelper:
    """Helper for converting upstream/downstream custom IDs and sending messages."""

    def __init__(self, corpid: str, corpsecret: str, agentid: int):
        """Initialize WeCom self-built application configuration."""
        self.corpid = corpid
        self.corpsecret = corpsecret
        self.agentid = agentid
        self.access_token: Optional[str] = None
        self.headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Content-Type": "application/json",
        }

    def get_access_token(self) -> bool:
        """Fetch the access token required by the WeCom API."""
        logging.info("开始请求企业微信 Access Token...")
        url = "https://qyapi.weixin.qq.com/cgi-bin/gettoken"
        params = {"corpid": self.corpid, "corpsecret": self.corpsecret}

        try:
            response = requests.get(url, params=params, timeout=10, headers=self.headers)
            response.raise_for_status()
            res_json = response.json()
            if res_json.get("errcode") == 0:
                self.access_token = res_json.get("access_token")
                logging.info("Access Token 获取成功。")
                return True

            logging.error("Token获取失败: %s", res_json)
            return False
        except requests.RequestException as exc:
            logging.error("请求Token发生网络异常: %s", exc)
            return False
        except ValueError:
            logging.error("请求Token返回非JSON内容: %s", response.text)
            return False

    def convert_custom_id_to_userid(self, custom_id: str) -> Optional[str]:
        """Convert a UI custom_id into the userid required for messaging."""
        if not self.access_token and not self.get_access_token():
            return None

        logging.info("【ID转换】正在将界面编号 [%s] 提交至企业微信转换接口...", custom_id)
        url = (
            "https://qyapi.weixin.qq.com/cgi-bin/corpgroup/user/get_userid"
            f"?access_token={self.access_token}"
        )
        payload = {"custom_id": custom_id}

        try:
            response = requests.post(url, json=payload, headers=self.headers, timeout=10)
            logging.info("接口响应状态码: %s", response.status_code)
            response.raise_for_status()

            if not response.text:
                logging.error("【错误】企业微信服务器返回了空内容，请检查网络或应用共享状态。")
                return None

            res_json = response.json()
            if res_json.get("errcode") == 0:
                real_userid = res_json.get("userid")
                logging.info("【成功】转换成功！真实开发ID为: %s", real_userid)
                return real_userid

            logging.error("【错误】ID转换接口返回错误！错误信息: %s", res_json)
            return None
        except requests.RequestException as exc:
            logging.error("ID转换请求过程中发生网络异常: %s", exc)
            return None
        except ValueError:
            logging.error("【解析异常】无法解析接口返回的JSON数据。服务器返回的原始文本为:\n%s", response.text)
            return None

    def send_text_message(self, real_userid: str, content: str) -> bool:
        """Send a text message to the converted encrypted userid."""
        if not self.access_token and not self.get_access_token():
            return False

        logging.info("【准备发送】目标真实接收人ID: %s", real_userid)
        url = f"https://qyapi.weixin.qq.com/cgi-bin/message/send?access_token={self.access_token}"
        payload = {
            "touser": real_userid,
            "msgtype": "text",
            "agentid": self.agentid,
            "text": {"content": content},
            "safe": 0,
            "enable_id_trans": 1,
        }

        try:
            response = requests.post(url, json=payload, headers=self.headers, timeout=10)
            response.raise_for_status()
            res_json = response.json()

            if res_json.get("errcode") == 0:
                logging.info("🎉【大功告成】应用消息已成功发送。")
                return True

            logging.error("消息投递失败，接口返回: %s", res_json)
            return False
        except requests.RequestException as exc:
            logging.error("消息发送网络异常: %s", exc)
            return False
        except ValueError:
            logging.error("消息发送返回非JSON内容: %s", response.text)
            return False


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="转换企业微信上下游 custom_id 并发送文本消息。")
    parser.add_argument("--corpid", default=os.getenv("WECOM_CORP_ID"), required=not os.getenv("WECOM_CORP_ID"))
    parser.add_argument("--corpsecret", default=os.getenv("WECOM_CORP_SECRET"), required=not os.getenv("WECOM_CORP_SECRET"))
    parser.add_argument("--agentid", type=int, default=os.getenv("WECOM_AGENT_ID"), required=not os.getenv("WECOM_AGENT_ID"))
    parser.add_argument("--custom-id", default=os.getenv("WECOM_CUSTOM_ID"), required=not os.getenv("WECOM_CUSTOM_ID"))
    parser.add_argument(
        "--message",
        default=os.getenv("WECOM_MESSAGE", "【自动通知】您好，这是来自上游自动化脚本的穿透测试消息，请知悉。"),
    )
    return parser.parse_args()


def main() -> int:
    logging.info("========== 上下游全自动转换并发信脚本启动 ==========")
    args = parse_args()
    helper = WeComUpstreamHelper(corpid=args.corpid, corpsecret=args.corpsecret, agentid=args.agentid)

    real_id = helper.convert_custom_id_to_userid(custom_id=args.custom_id)
    if real_id and helper.send_text_message(real_userid=real_id, content=args.message):
        logging.info("========== 脚本流执行完毕 ==========")
        return 0

    logging.error("由于ID转换或消息发送未能成功，脚本提前终止。")
    logging.info("========== 脚本流执行完毕 ==========")
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
