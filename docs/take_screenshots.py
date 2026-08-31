# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import asyncio
import os
from playwright.async_api import async_playwright

BASE_URL = "http://192.168.100.16:15054/"
OUT_DIR = os.path.join(os.path.dirname(__file__), "screenshots")
os.makedirs(OUT_DIR, exist_ok=True)

async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page(viewport={"width": 1400, "height": 900})

        print("正在访问系统首页...")
        await page.goto(BASE_URL, wait_until="networkidle", timeout=30000)
        await page.wait_for_timeout(1500)

        # 截图1: 首页总览（默认Tab1 文档上传）
        await page.screenshot(path=os.path.join(OUT_DIR, "01_upload.png"), full_page=False)
        print("✅ 截图1: 文档上传页")

        # 切换到 Tab2: 文档比对
        tabs = page.locator(".el-tabs__item")
        tab_count = await tabs.count()
        print(f"找到 {tab_count} 个标签")
        
        if tab_count >= 2:
            await tabs.nth(1).click()
            await page.wait_for_timeout(1000)
            await page.screenshot(path=os.path.join(OUT_DIR, "02_compare.png"), full_page=False)
            print("✅ 截图2: 文档比对页")

        # 切换到 Tab3: 标准文档管理
        if tab_count >= 3:
            await tabs.nth(2).click()
            await page.wait_for_timeout(1000)
            await page.screenshot(path=os.path.join(OUT_DIR, "03_standard.png"), full_page=False)
            print("✅ 截图3: 标准文档管理页")

        # 切换到 Tab4: 操作历史
        if tab_count >= 4:
            await tabs.nth(3).click()
            await page.wait_for_timeout(1000)
            await page.screenshot(path=os.path.join(OUT_DIR, "04_history.png"), full_page=False)
            print("✅ 截图4: 操作历史页")

        # 回到 Tab1 截全页
        await tabs.nth(0).click()
        await page.wait_for_timeout(800)
        # 宽屏截图，展示完整布局
        await page.screenshot(path=os.path.join(OUT_DIR, "00_overview.png"), full_page=True)
        print("✅ 截图0: 首页全页截图")

        await browser.close()
        print(f"\n所有截图已保存至: {OUT_DIR}")

if __name__ == "__main__":
    asyncio.run(main())
