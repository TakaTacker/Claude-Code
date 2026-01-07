#!/usr/bin/env python3
"""
実験データ整理ツール
data/フォルダ内のCSVファイルを整理し、Excelファイルに出力する
"""

import os
import re
from pathlib import Path
from datetime import datetime
import pandas as pd
from typing import List, Dict, Optional, Tuple


def find_csv_files(data_dir: str = "data") -> List[Path]:
    """
    指定されたディレクトリ配下の全CSVファイルを再帰的に検索
    
    Args:
        data_dir: 検索対象のディレクトリ
    
    Returns:
        CSVファイルのPathオブジェクトのリスト
    """
    data_path = Path(data_dir)
    if not data_path.exists():
        print(f"警告: {data_dir} ディレクトリが存在しません")
        return []
    
    csv_files = list(data_path.rglob("*.csv"))
    print(f"{len(csv_files)}個のCSVファイルを発見しました")
    return csv_files


def parse_filename(filename: str) -> Dict[str, Optional[str]]:
    """
    ファイル名から日付、実験条件、サンプル番号を抽出
    
    ファイル名パターン: YYYYMMDD_条件1_条件2_..._sample_XX.csv
    
    Args:
        filename: 解析対象のファイル名（拡張子なし）
    
    Returns:
        抽出した情報を含む辞書
    """
    result = {
        "date": None,
        "conditions": None,
        "sample_number": None,
        "parse_status": "解析不可"
    }
    
    # 日付パターン (YYYYMMDD)
    date_pattern = r'^(\d{8})_'
    date_match = re.match(date_pattern, filename)
    
    if not date_match:
        return result
    
    date_str = date_match.group(1)
    
    # 日付をYYYY-MM-DD形式に変換
    try:
        date_obj = datetime.strptime(date_str, "%Y%m%d")
        result["date"] = date_obj.strftime("%Y-%m-%d")
    except ValueError:
        return result
    
    # サンプル番号パターン (sample_XX)
    sample_pattern = r'sample_(\d+)'
    sample_match = re.search(sample_pattern, filename)
    
    if sample_match:
        result["sample_number"] = f"sample_{sample_match.group(1)}"
    
    # 実験条件の抽出 (日付とサンプル番号の間の部分)
    # 日付の後ろから、sample_の前までを抽出
    condition_pattern = r'^\d{8}_(.+?)(?:_sample_\d+)?$'
    condition_match = re.match(condition_pattern, filename)
    
    if condition_match:
        conditions_str = condition_match.group(1)
        # sample_XXがある場合は、それより前の部分を抽出
        if sample_match:
            conditions_str = filename[9:sample_match.start()-1]  # 日付(8桁)+_ の後から
        
        # 条件をカンマ区切りに変換
        conditions = conditions_str.replace('_', ', ')
        result["conditions"] = conditions
        result["parse_status"] = "成功"
    
    return result


def get_csv_info(file_path: Path) -> Dict[str, any]:
    """
    CSVファイルの情報を取得
    
    Args:
        file_path: CSVファイルのPath
    
    Returns:
        ファイル情報を含む辞書
    """
    info = {
        "file_path": str(file_path),
        "file_name": file_path.name,
        "file_size_kb": round(file_path.stat().st_size / 1024, 2),
        "last_modified": datetime.fromtimestamp(file_path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
        "row_count": None
    }
    
    # CSVの行数を取得
    try:
        df = pd.read_csv(file_path)
        info["row_count"] = len(df)
    except Exception as e:
        info["row_count"] = "読取エラー"
        print(f"  警告: {file_path.name} の読み取りに失敗: {str(e)}")
    
    return info


def process_csv_files(csv_files: List[Path]) -> Tuple[pd.DataFrame, Dict[str, int]]:
    """
    CSVファイルのリストを処理し、データフレームを作成
    
    Args:
        csv_files: CSVファイルのPathリスト
    
    Returns:
        (データフレーム, 処理結果のサマリー)
    """
    data_list = []
    summary = {"success": 0, "failed": 0, "total": len(csv_files)}
    
    print("\nファイルを処理中...")
    for i, file_path in enumerate(csv_files, 1):
        print(f"  [{i}/{len(csv_files)}] {file_path.name}")
        
        # ファイル情報取得
        file_info = get_csv_info(file_path)
        
        # ファイル名解析
        filename_without_ext = file_path.stem
        parsed = parse_filename(filename_without_ext)
        
        # データを統合
        row_data = {
            "ファイルパス": file_info["file_path"],
            "ファイル名": file_info["file_name"],
            "日付": parsed["date"],
            "実験条件": parsed["conditions"],
            "サンプル番号": parsed["sample_number"],
            "ファイルサイズ(KB)": file_info["file_size_kb"],
            "CSVの行数": file_info["row_count"],
            "最終更新日時": file_info["last_modified"],
        }
        
        data_list.append(row_data)
        
        if parsed["parse_status"] == "成功":
            summary["success"] += 1
        else:
            summary["failed"] += 1
    
    df = pd.DataFrame(data_list)
    return df, summary


def save_to_excel(df: pd.DataFrame, output_file: str = "experiment_data_list.xlsx") -> bool:
    """
    データフレームをExcelファイルに保存
    
    Args:
        df: 保存するデータフレーム
        output_file: 出力ファイル名
    
    Returns:
        保存成功時True
    """
    output_path = Path(output_file)
    
    # 既存ファイルがある場合は上書き確認
    if output_path.exists():
        response = input(f"\n{output_file} は既に存在します。上書きしますか？ (y/n): ")
        if response.lower() != 'y':
            print("処理を中止しました")
            return False
    
    try:
        # Excelに保存
        df.to_excel(output_file, index=False, engine='openpyxl')
        print(f"\n✓ {output_file} に保存しました")
        return True
    except Exception as e:
        print(f"\nエラー: Excelファイルの保存に失敗しました: {str(e)}")
        return False


def main():
    """メイン処理"""
    print("=" * 60)
    print("実験データ整理ツール")
    print("=" * 60)
    
    # CSVファイルを検索
    csv_files = find_csv_files("data")
    
    if not csv_files:
        print("CSVファイルが見つかりませんでした")
        return
    
    # ファイルを処理
    df, summary = process_csv_files(csv_files)
    
    # 処理結果サマリーを表示
    print("\n" + "=" * 60)
    print("処理結果サマリー")
    print("=" * 60)
    print(f"総ファイル数: {summary['total']}")
    print(f"解析成功: {summary['success']}")
    print(f"解析失敗: {summary['failed']}")
    
    # Excelに保存
    if save_to_excel(df):
        print("\n処理が完了しました")
    

if __name__ == "__main__":
    main()
