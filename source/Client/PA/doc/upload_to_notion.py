#!/usr/bin/env python3
"""
將 doc 目錄中的 md 檔案上傳到 Notion
使用 Notion API 創建頁面
"""
import os
import json
import re
from pathlib import Path

# 主頁面 ID (從之前的創建結果中獲取)
PARENT_PAGE_ID = "2bbdd498-54ef-81a5-90df-e2d3de448d76"

# 文檔列表
DOCS = [
    "IEPA02_技術分析報告.md",
    "IEPA02_SQL語法清單.md",
    "IEPA02_商業邏輯文檔.md",
    "IEPA02_函數對應表.md",
    "IEPA02_系統分析圖表.md",
    "IEPA02_業務流程驗證文檔.md",
    "IEPA02_表單詳細分析文檔.md",
    "IEPA02_UI_SQL欄位對應文檔.md",
    "IEPA02_分析文檔總覽.md",
]

def read_md_file(filepath):
    """讀取 markdown 檔案內容"""
    with open(filepath, 'r', encoding='utf-8') as f:
        return f.read()

def convert_md_to_notion_content(md_content):
    """將 Markdown 轉換為 Notion 內容格式"""
    # Notion 使用 Notion-flavored Markdown
    # 基本轉換：保持原樣，Notion 會自動處理大部分 Markdown
    return md_content

def main():
    """主函數"""
    doc_dir = Path(__file__).parent
    
    print("準備上傳的文檔:")
    for doc in DOCS:
        filepath = doc_dir / doc
        if filepath.exists():
            size = filepath.stat().st_size
            lines = len(open(filepath, 'r', encoding='utf-8').readlines())
            print(f"  - {doc}: {size:,} bytes, {lines} lines")
        else:
            print(f"  - {doc}: 檔案不存在")
    
    print(f"\n主頁面 ID: {PARENT_PAGE_ID}")
    print("\n請使用 Notion MCP 工具手動上傳這些文檔")
    print("或使用 Notion API 批量上傳")

if __name__ == "__main__":
    main()

