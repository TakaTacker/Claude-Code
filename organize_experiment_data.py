#!/usr/bin/env python3
"""
実験データ整理ツール
data/フォルダ内のCSVファイルを解析してExcelファイルに出力します。
"""

import os
import re
from pathlib import Path
from datetime import datetime
import pandas as pd
from typing import Dict, List, Optional


class ExperimentDataOrganizer:
    """実験データを整理するクラス"""

    def __init__(self, data_dir: str = "data"):
        self.data_dir = Path(data_dir)
        self.results: List[Dict] = []
        self.success_count = 0
        self.error_count = 0

    def find_csv_files(self) -> List[Path]:
        """data/フォルダ内の全CSVファイルを再帰的に検索"""
        if not self.data_dir.exists():
            print(f"エラー: {self.data_dir} フォルダが見つかりません。")
            return []

        csv_files = list(self.data_dir.rglob("*.csv"))
        print(f"CSVファイルを {len(csv_files)} 個検出しました。")
        return csv_files

    def parse_filename(self, filename: str) -> Dict[str, Optional[str]]:
        """
        ファイル名から情報を抽出

        パターン: YYYYMMDD_条件1_条件2_..._sample_XX.csv

        Returns:
            dict: {
                'date': 'YYYY-MM-DD' or None,
                'conditions': '条件1,条件2,...' or None,
                'sample_number': 'XX' or None,
                'parse_status': 'success' or 'failed'
            }
        """
        result = {
            'date': None,
            'conditions': None,
            'sample_number': None,
            'parse_status': 'failed'
        }

        # ファイル名から拡張子を除去
        name_without_ext = filename.replace('.csv', '')

        # 日付パターン (YYYYMMDD)
        date_pattern = r'^(\d{4})(\d{2})(\d{2})_'
        date_match = re.match(date_pattern, name_without_ext)

        if not date_match:
            return result

        # 日付を抽出してYYYY-MM-DD形式に変換
        year, month, day = date_match.groups()
        try:
            date_obj = datetime(int(year), int(month), int(day))
            result['date'] = date_obj.strftime('%Y-%m-%d')
        except ValueError:
            return result

        # サンプル番号パターン (sample_XX)
        sample_pattern = r'sample_(\d+)'
        sample_match = re.search(sample_pattern, name_without_ext)

        if not sample_match:
            return result

        result['sample_number'] = sample_match.group(1)

        # 実験条件を抽出 (日付とサンプル番号の間の部分)
        # YYYYMMDD_[条件部分]_sample_XX のパターン
        conditions_pattern = r'^\d{8}_(.+)_sample_\d+$'
        conditions_match = re.match(conditions_pattern, name_without_ext)

        if conditions_match:
            conditions_str = conditions_match.group(1)
            # アンダースコアで区切られた条件をカンマ区切りに変換
            conditions_list = conditions_str.split('_')
            result['conditions'] = ','.join(conditions_list)
            result['parse_status'] = 'success'

        return result

    def get_file_info(self, file_path: Path) -> Dict:
        """
        CSVファイルの情報を取得

        Returns:
            dict: {
                'file_path': 相対パス,
                'filename': ファイル名,
                'file_size_kb': ファイルサイズ (KB),
                'row_count': 行数 or 'エラー',
                'last_modified': 最終更新日時
            }
        """
        info = {
            'file_path': str(file_path.relative_to(self.data_dir.parent)),
            'filename': file_path.name,
            'file_size_kb': round(file_path.stat().st_size / 1024, 2),
            'row_count': '読取エラー',
            'last_modified': datetime.fromtimestamp(
                file_path.stat().st_mtime
            ).strftime('%Y-%m-%d %H:%M:%S')
        }

        # CSV行数を取得
        try:
            df = pd.read_csv(file_path)
            info['row_count'] = len(df)
        except Exception as e:
            info['row_count'] = f'読取エラー: {str(e)[:30]}'

        return info

    def process_file(self, file_path: Path) -> Dict:
        """
        1つのCSVファイルを処理

        Returns:
            dict: 全ての情報を含む辞書
        """
        # ファイル基本情報
        file_info = self.get_file_info(file_path)

        # ファイル名解析
        parsed_info = self.parse_filename(file_path.name)

        # 結果を結合
        result = {
            'ファイルパス': file_info['file_path'],
            'ファイル名': file_info['filename'],
            '日付': parsed_info['date'] if parsed_info['parse_status'] == 'success' else '解析不可',
            '実験条件': parsed_info['conditions'] if parsed_info['parse_status'] == 'success' else '解析不可',
            'サンプル番号': parsed_info['sample_number'] if parsed_info['parse_status'] == 'success' else '解析不可',
            'ファイルサイズ(KB)': file_info['file_size_kb'],
            'CSV行数': file_info['row_count'],
            '最終更新日時': file_info['last_modified']
        }

        # 統計を更新
        if parsed_info['parse_status'] == 'success':
            self.success_count += 1
        else:
            self.error_count += 1

        return result

    def save_to_excel(self, output_file: str = "experiment_data_list.xlsx") -> bool:
        """
        結果をExcelファイルに保存

        Returns:
            bool: 成功したらTrue
        """
        if not self.results:
            print("エラー: 保存するデータがありません。")
            return False

        # 上書き確認
        output_path = Path(output_file)
        if output_path.exists():
            response = input(f"\n{output_file} は既に存在します。上書きしますか? (y/n): ")
            if response.lower() != 'y':
                print("キャンセルしました。")
                return False

        try:
            # DataFrameに変換
            df = pd.DataFrame(self.results)

            # Excelファイルに保存
            df.to_excel(output_file, index=False, engine='openpyxl')
            print(f"\n✓ {output_file} に保存しました。")
            return True

        except Exception as e:
            print(f"\nエラー: Excel保存に失敗しました - {e}")
            return False


def main():
    """メイン処理"""
    print("=" * 60)
    print("実験データ整理ツール")
    print("=" * 60)

    organizer = ExperimentDataOrganizer()

    # ステップ1: ファイル一覧取得
    print("\n[1/4] CSVファイルを検索中...")
    csv_files = organizer.find_csv_files()

    if not csv_files:
        print("処理するCSVファイルがありません。")
        return

    # ステップ2: ファイル処理
    print("\n[2/4] ファイルを処理中...")
    for i, csv_file in enumerate(csv_files, 1):
        print(f"  [{i}/{len(csv_files)}] {csv_file.name} を処理中...")
        result = organizer.process_file(csv_file)
        organizer.results.append(result)

    # ステップ3: 処理結果のサマリー表示
    print("\n[3/4] 処理結果サマリー")
    print(f"  成功: {organizer.success_count} 件")
    print(f"  失敗: {organizer.error_count} 件")
    print(f"  合計: {len(csv_files)} 件")

    # ステップ4: Excel出力
    print("\n[4/4] Excelファイルに出力中...")
    if organizer.save_to_excel():
        print("\n" + "=" * 60)
        print("処理が完了しました!")
        print("=" * 60)
    else:
        print("\n処理が中断されました。")


if __name__ == "__main__":
    main()
