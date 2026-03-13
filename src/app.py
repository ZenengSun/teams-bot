# import asyncio
# import re

# from azure.identity import ManagedIdentityCredential
# from microsoft.teams.api import MessageActivity, TypingActivityInput
# from microsoft.teams.apps import ActivityContext, App
# from config import Config

# config = Config()

# def create_token_factory():
#     def get_token(scopes, tenant_id=None):
#         credential = ManagedIdentityCredential(client_id=config.APP_ID)
#         if isinstance(scopes, str):
#             scopes_list = [scopes]
#         else:
#             scopes_list = scopes
#         token = credential.get_token(*scopes_list)
#         return token.token
#     return get_token

# app = App(
#     token=create_token_factory() if config.APP_TYPE == "UserAssignedMsi" else None
# )

# @app.on_message_pattern(re.compile(r"hello|hi|greetings"))
# async def handle_greeting(ctx: ActivityContext[MessageActivity]) -> None:
#     """Handle greeting messages."""
#     await ctx.send("Hello! How can I assist you today?")


# @app.on_message
# async def handle_message(ctx: ActivityContext[MessageActivity]):
#     """Handle message activities using the new generated handler system."""
#     await ctx.reply(TypingActivityInput())

#     if "reply" in ctx.activity.text.lower():
#         await ctx.reply("Hello! How can I assist you today?")
#     else:
#         await ctx.send(f"You said '{ctx.activity.text}'")


# if __name__ == "__main__":
#     asyncio.run(app.start())

import asyncio
import re
import aiohttp
from microsoft.teams.api import MessageActivity, TypingActivityInput
from microsoft.teams.apps import ActivityContext, App
from config import Config

config = Config()

app = App()

# KMS API地址
# KMS_API_URL = "http://localhost:8000/query"
KMS_API_URL = "http://192.168.110.8:8000/query"

async def query_kms(user_message: str) -> dict:
    """调用 IntelliKnow-KMS 的查询接口"""
    try:
        async with aiohttp.ClientSession() as session:
            async with session.post(
                KMS_API_URL,
                json={"query": user_message, "platform": "teams"},
                timeout=10
            ) as response:
                if response.status == 200:
                    return await response.json()
                else:
                    return {"error": f"API返回错误: {response.status}"}
    except Exception as e:
        return {"error": f"调用失败: {str(e)}"}

@app.on_message_pattern(re.compile(r"hello|hi|greetings|你好|在吗"))
async def handle_greeting(ctx: ActivityContext[MessageActivity]) -> None:
    """处理问候消息"""
    greeting_responses = {
        "zh": "你好！我是 IntelliKnow 知识助手，可以帮你查询 HR、财务、法务等问题。",
        "en": "Hello! I'm IntelliKnow assistant. I can help you with HR, Finance, Legal queries."
    }
    # 简单判断语言
    text = ctx.activity.text
    if any(chinese in text for chinese in ["你好", "在吗"]):
        await ctx.send(greeting_responses["zh"])
    else:
        await ctx.send(greeting_responses["en"])

@app.on_message_pattern(re.compile(r"help|帮助"))
async def handle_help(ctx: ActivityContext[MessageActivity]) -> None:
    """处理帮助请求"""
    help_text = """
**IntelliKnow 知识助手使用指南**

你可以问我以下类型的问题：

📋 **HR相关问题**：
- 年假有多少天？
- 病假需要什么证明？
- 加班怎么算？

💰 **财务相关问题**：
- 出差住宿标准是多少？
- 报销流程是什么？
- 采购需要什么审批？

⚖️ **法务相关问题**：
- 合同有效期多久？
- 保密协议违约金多少？

直接发送问题，我会从知识库中查找答案。
"""
    await ctx.send(help_text)

@app.on_message
async def handle_message(ctx: ActivityContext[MessageActivity]):
    """处理所有其他消息，调用 KMS API"""
    user_message = ctx.activity.text
    
    # 先发送"正在输入"状态
    await ctx.reply(TypingActivityInput())
    
    # 调用KMS API
    result = await query_kms(user_message)
    
    if "error" in result:
        await ctx.send(f"❌ {result['error']}")
    else:
        # 格式化回复
        intent = result['intent']['intent']
        confidence = result['intent']['confidence']
        answer = result['response']
        sources = result.get('sources', [])
        
        # 主回复
        reply = f"**{intent}** (置信度: {confidence:.2f})\n\n{answer}"
        
        # 如果有来源，添加来源信息
        if sources:
            source_names = list(set([s['filename'] for s in sources]))
            if source_names:
                reply += f"\n\n📚 *信息来源*: {', '.join(source_names[:2])}"
        
        await ctx.send(reply)

if __name__ == "__main__":
    asyncio.run(app.start())