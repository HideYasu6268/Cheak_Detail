"""試算表突合デスクトップアプリ

試算表データはExcelから直接コピー&ペーストして取り込み、
帳票データフォルダ内の内訳書(*.xlsx)と自動で突合する。
"""
import os
import shutil
import stat
import sys
import tempfile
import time
import webbrowser
from pathlib import Path
from tkinter import Menu, filedialog, messagebox, ttk

import customtkinter as ctk
import pandas as pd

import reconcile_core as core

# PyInstallerでexe化した場合、__file__は一時展開フォルダを指してしまうため、
# exe自体の場所を基準にする(帳票データフォルダの自動検出・参照ダイアログ用)
if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).parent
else:
    BASE_DIR = Path(__file__).parent

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

JUDGE_TAGS = {
    "一致": "match",
    "不一致": "mismatch",
    "試算表に一致金額なし": "nocode",
    "内訳に該当金額なし": "nocode",
    "内訳書に一致金額なし": "nocode",
}

# 各結果タブが「どちらのデータを主導に、どちらへ突合しているか」を示す表示文言
DIRECTION_LABELS = {
    "科目合計突合": "内訳書データ → 試算表データ",
    "補助明細突合": "補助一覧 → 内訳書データ",
}


def _force_remove_readonly(func, path, exc_info):
    """shutil.rmtreeのonerrorハンドラ。

    エクスポート直後のファイルは読み取り専用属性が付いていることがあり、
    それがWinError 5(アクセスが拒否されました)の原因になるため、
    属性を外して削除を再試行する。
    """
    os.chmod(path, stat.S_IWRITE)
    func(path)


def _rmtree_with_retry(path: Path, attempts: int = 5, delay_sec: float = 0.3):
    """フォルダ削除を数回リトライする。

    中身を全て削除した直後のフォルダ自体の削除(rmdir)だけが
    WinError 5で失敗することがある。ウイルス対策ソフトやエクスプローラーの
    サムネイル生成など、他プロセスがフォルダを一瞬だけ開くことによる
    一時的なロックが原因のことが多く、少し待って再試行すれば解消する
    ケースが多いため、間隔を空けて複数回試す。
    """
    last_error: Exception | None = None
    for i in range(attempts):
        try:
            shutil.rmtree(path, onerror=_force_remove_readonly)
            return
        except Exception as e:
            last_error = e
            if not path.exists():
                return  # 削除自体は完了している(rmdir後の後始末で例外が出ただけ)
            if i < attempts - 1:
                time.sleep(delay_sec)
    raise last_error


def find_default_breakdown_dir() -> Path | None:
    candidates = sorted(BASE_DIR.glob("帳票データ_*"))
    return candidates[-1] if candidates else None


class TablePane(ctk.CTkFrame):
    """DataFrameをTreeviewで表示するだけの部品"""

    def __init__(self, master):
        super().__init__(master, fg_color="transparent")
        self.tree = ttk.Treeview(self, show="headings")
        vsb = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self.tree.tag_configure("match", background="#dff0d8")
        self.tree.tag_configure("mismatch", background="#f8d7da")
        self.tree.tag_configure("nocode", background="#fff3cd")

    def set_dataframe(self, df: pd.DataFrame, judge_col: str | None = None):
        self.tree.delete(*self.tree.get_children())
        columns = list(df.columns)
        self.tree["columns"] = columns
        numeric_cols = {col for col in columns if pd.api.types.is_numeric_dtype(df[col])}
        for col in columns:
            self.tree.heading(col, text=col)
            width = max(80, min(220, 12 * len(str(col)) + 20))
            anchor = "e" if col in numeric_cols else "w"
            self.tree.column(col, width=width, anchor=anchor)

        for _, row in df.iterrows():
            values = [
                "" if pd.isna(v) else (f"{v:,}" if col in numeric_cols else v)
                for col, v in zip(columns, row.tolist())
            ]
            tag = ""
            if judge_col and judge_col in df.columns:
                tag = JUDGE_TAGS.get(row[judge_col], "")
            self.tree.insert("", "end", values=values, tags=(tag,) if tag else ())


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("試算表突合アプリ")
        self.geometry("1180x820")

        self.trial_balance: pd.DataFrame | None = None
        self.sub_ledger: pd.DataFrame | None = None
        self.breakdown_df: pd.DataFrame | None = None
        self.results: dict[str, pd.DataFrame] | None = None

        self._build_top_bar()
        self._build_main_paned()
        self._build_status_bar()

        default_dir = find_default_breakdown_dir()
        if default_dir:
            self.folder_entry.insert(0, str(default_dir))

    # --- UI構築 ---------------------------------------------------------
    def _build_top_bar(self):
        frame = ctk.CTkFrame(self)
        frame.pack(fill="x", padx=12, pady=(12, 6))

        ctk.CTkLabel(frame, text="内訳書フォルダ:").pack(side="left", padx=(8, 4))
        self.folder_entry = ctk.CTkEntry(frame)
        self.folder_entry.pack(side="left", fill="x", expand=True, padx=4)
        ctk.CTkButton(frame, text="参照...", width=80, command=self._choose_folder).pack(
            side="left", padx=4
        )

    def _build_main_paned(self):
        """貼り付けエリアと結果表示エリアの間にドラッグ可能な仕切りを設ける。

        貼り付けは最初だけ使い、突合後は結果を広く見たいという使い方
        に合わせて、上下の配分をユーザーがドラッグで自由に変えられる
        ようにする(既定では結果側を広めに確保)。
        """
        self.main_paned = ttk.PanedWindow(self, orient="vertical")
        self.main_paned.pack(fill="both", expand=True, padx=12, pady=6)

        paste_frame = ctk.CTkFrame(self.main_paned, fg_color="transparent")
        self._build_paste_area(paste_frame)
        self.main_paned.add(paste_frame, weight=1)

        lower_frame = ctk.CTkFrame(self.main_paned, fg_color="transparent")
        self._build_action_bar(lower_frame)
        self._build_result_tabs(lower_frame)
        self.main_paned.add(lower_frame, weight=5)

    def _build_paste_area(self, frame):
        left = ctk.CTkFrame(frame, fg_color="transparent")
        left.pack(side="left", fill="both", expand=True, padx=(4, 4), pady=4)
        right = ctk.CTkFrame(frame, fg_color="transparent")
        right.pack(side="left", fill="both", expand=True, padx=(4, 4), pady=4)

        self.paste_box = self._build_paste_column(
            left,
            title="試算表データ(必須・キーパーからコピーしたデータをそのまま貼り付け)",
            loader=self._load_trial_balance,
        )
        self.sub_paste_box = self._build_paste_column(
            right,
            title="補助一覧データ(任意)",
            loader=self._load_sub_ledger,
        )

    def _build_paste_column(self, parent, *, title, loader) -> ctk.CTkTextbox:
        ctk.CTkLabel(parent, text=title, wraplength=460, justify="left", anchor="w").pack(
            fill="x", padx=4, pady=(2, 4)
        )

        box = ctk.CTkTextbox(parent, height=260)
        box.pack(fill="both", expand=True, padx=4, pady=(0, 4))

        paste_handler = self._make_paste_handler(box, loader)
        box.bind("<<Paste>>", paste_handler)
        self._add_paste_context_menu(box, paste_handler)
        box.bind("<Return>", self._on_paste_area_return)
        # TextウィジェットはCtrl+Tabで次のウィジェットへフォーカスを逃がす
        # 組み込みの優先バインディングを持つため、bind_allより優先させる
        # 必要がある(ウィジェット単位のbindはクラス側のbindより優先される)
        box.bind("<Control-Tab>", self._cycle_result_tab)
        return box

    def _on_paste_area_return(self, event=None):
        """貼り付けエリアでEnterを押したら、そのまま突合を実行する"""
        self._run_reconciliation()
        return "break"

    def _make_paste_handler(self, box: ctk.CTkTextbox, loader):
        """クリップボード貼り付けを自前で実装する。

        既定の<<Paste>>処理(tk_textPaste)は、選択範囲が無い状態だと
        内部のdelete sel.first/sel.lastが失敗し、貼り付け自体が
        無反応になることがあるため、selectionの有無に依存しない形で
        自前実装し、貼り付け後に自動読み込みも行う。
        """

        def handler(event=None):
            try:
                text = self.clipboard_get()
            except Exception:
                return "break"
            try:
                box.delete("sel.first", "sel.last")
            except Exception:
                pass
            box.insert("insert", text)
            self.after(10, lambda: loader(interactive=False))
            return "break"

        return handler

    def _add_paste_context_menu(self, box: ctk.CTkTextbox, paste_handler):
        menu = Menu(self, tearoff=0)
        menu.add_command(label="貼り付け", command=lambda: paste_handler())

        def show_menu(event):
            menu.tk_popup(event.x_root, event.y_root)

        box.bind("<Button-3>", show_menu)

    def _build_action_bar(self, parent):
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.pack(fill="x", padx=12, pady=6)
        ctk.CTkButton(frame, text="突合を実行", command=self._run_reconciliation).pack(
            side="left", padx=8
        )
        ctk.CTkButton(frame, text="🖨️ 印刷", width=100, command=self._print_current_tab).pack(
            side="left", padx=4
        )
        self.direction_label = ctk.CTkLabel(
            frame,
            text="",
            anchor="e",
            text_color="black",
            font=ctk.CTkFont(size=16, weight="bold"),
        )
        self.direction_label.pack(side="right", fill="x", expand=True, padx=8)

    def _build_result_tabs(self, parent):
        self.tabview = ctk.CTkTabview(parent, command=self._on_tab_changed)
        self.tabview.pack(fill="both", expand=True, padx=12, pady=6)

        self.result_panes: dict[str, TablePane] = {}
        for name in ("科目合計突合", "補助明細突合"):
            tab = self.tabview.add(name)
            pane = TablePane(tab)
            pane.pack(fill="both", expand=True)
            self.result_panes[name] = pane

        self._on_tab_changed()
        self.bind_all("<Control-Tab>", self._cycle_result_tab)

    def _on_tab_changed(self):
        self.direction_label.configure(text=DIRECTION_LABELS.get(self.tabview.get(), ""))

    def _cycle_result_tab(self, event=None):
        """Ctrl+Tabで結果表示タブ(科目合計突合/補助明細突合)を切り替える"""
        names = list(self.result_panes.keys())
        current = self.tabview.get()
        next_index = (names.index(current) + 1) % len(names) if current in names else 0
        self.tabview.set(names[next_index])
        self._on_tab_changed()
        return "break"

    def _build_status_bar(self):
        self.status_label = ctk.CTkLabel(self, text="", anchor="w")
        self.status_label.pack(fill="x", padx=16, pady=(0, 8))

    # --- イベント処理 -----------------------------------------------------
    def _choose_folder(self):
        path = filedialog.askdirectory(initialdir=str(BASE_DIR))
        if path:
            self.folder_entry.delete(0, "end")
            self.folder_entry.insert(0, path)

    def _load_trial_balance(self, interactive: bool = True) -> bool:
        text = self.paste_box.get("1.0", "end")
        try:
            tb = core.parse_trial_balance_text(text)
        except ValueError as e:
            if interactive:
                messagebox.showerror("試算表の読み込みエラー", str(e))
            else:
                self._set_status(f"貼り付け内容を確認してください: {e}")
            return False
        except Exception as e:  # 想定外のデータ形式(exeはコンソールが無く無反応に見えるため必ずダイアログを出す)
            if interactive:
                messagebox.showerror("試算表の読み込みエラー", f"予期しないエラーです。\n{e}")
            else:
                self._set_status(f"貼り付け内容を確認してください: {e}")
            return False

        self.trial_balance = tb
        if not interactive:
            self._set_status(f"試算表を読み込みました({len(tb)}科目)。")
        return True

    def _load_sub_ledger(self, interactive: bool = True) -> bool:
        text = self.sub_paste_box.get("1.0", "end")
        if not text.strip():
            self.sub_ledger = None
            return False

        try:
            sub = core.parse_sub_ledger_text(text)
        except ValueError as e:
            self.sub_ledger = None
            if interactive:
                messagebox.showerror("補助一覧の読み込みエラー", str(e))
            else:
                self._set_status(f"補助一覧の貼り付け内容を確認してください: {e}")
            return False
        except Exception as e:  # 想定外のデータ形式(exeはコンソールが無く無反応に見えるため必ずダイアログを出す)
            self.sub_ledger = None
            if interactive:
                messagebox.showerror("補助一覧の読み込みエラー", f"予期しないエラーです。\n{e}")
            else:
                self._set_status(f"補助一覧の貼り付け内容を確認してください: {e}")
            return False

        if self.trial_balance is not None:
            # 勘定科目コードが会社によっては重複することがあり、その場合
            # name_map(コード→科目名)は非一意なindexになる。.map()は非一意な
            # indexを許容しないため、重複コードは先勝ちで一意化してから使う。
            name_map = self.trial_balance[core.TB_NAME_COL]
            name_map = name_map[~name_map.index.duplicated(keep="first")]
            missing = sub[core.SUB_ACCOUNT_NAME_COL].isna()
            sub.loc[missing, core.SUB_ACCOUNT_NAME_COL] = sub.loc[
                missing, core.SUB_ACCOUNT_CODE_COL
            ].map(name_map)

        self.sub_ledger = sub
        if not interactive:
            self._set_status(f"補助一覧を読み込みました({len(sub)}件の補助明細)。")
        return True

    def _run_reconciliation(self):
        if not self._load_trial_balance(interactive=True):
            return
        # 補助一覧は任意項目。貼り付けがあれば読み込むが、失敗しても突合自体は続行する
        if self.sub_paste_box.get("1.0", "end").strip():
            self._load_sub_ledger(interactive=True)
        else:
            self.sub_ledger = None

        folder_text = self.folder_entry.get().strip()
        if not folder_text:
            messagebox.showwarning("確認", "内訳書フォルダを指定してください。")
            return
        breakdown_dir = Path(folder_text)
        if not breakdown_dir.is_dir():
            messagebox.showerror("エラー", f"フォルダが見つかりません: {breakdown_dir}")
            return

        try:
            self.breakdown_df = core.load_breakdown_dir(breakdown_dir)
            self.results = core.run_reconciliation(
                self.breakdown_df, self.trial_balance, self.sub_ledger
            )
            notices = core.collect_notices(self.breakdown_df)

            totals_df = self.results["科目合計突合"]
            uncovered_df = self.results.get("試算表未使用科目", pd.DataFrame())
            # 内訳書→試算表と逆方向チェック(資本金より上の未使用科目)を合わせて試算表コード順に並べる
            frames = [df for df in (totals_df, uncovered_df) if not df.empty]
            display_df = (
                core.sort_by_tb_code(pd.concat(frames, ignore_index=True))
                if frames
                else totals_df
            )
            self.result_panes["科目合計突合"].set_dataframe(display_df, judge_col="判定")
            ok = int((totals_df["判定"] == "一致").sum()) if not totals_df.empty else 0
            ng = int((totals_df["判定"] != "一致").sum()) if not totals_df.empty else 0
            uncov = len(uncovered_df)
            status = f"科目合計突合: 一致 {ok} 件 / 不一致(要確認) {ng} 件 / 試算表未使用 {uncov} 件"

            sub_result_df = self.results.get("補助明細突合", pd.DataFrame())
            self.result_panes["補助明細突合"].set_dataframe(sub_result_df, judge_col="判定")
            if self.sub_ledger is not None:
                sub_ok = int((sub_result_df["判定"] == "一致").sum()) if not sub_result_df.empty else 0
                sub_ng = int((sub_result_df["判定"] != "一致").sum()) if not sub_result_df.empty else 0
                status += f" / 補助明細突合: 一致 {sub_ok} 件 / 不一致(要確認) {sub_ng} 件"
        except ValueError as e:
            messagebox.showerror("突合エラー", str(e))
            return
        except Exception as e:  # 予期しないエラー(exeはコンソールが無く無反応に見えるため必ずダイアログを出す)
            messagebox.showerror("突合エラー", f"突合処理中に予期しないエラーが発生しました。\n{e}")
            return

        self._set_status(status)
        self._expand_results_area()
        if notices:
            messagebox.showwarning("確認事項", "\n".join(notices))
        self._confirm_delete_breakdown_dir(breakdown_dir)

    def _confirm_delete_breakdown_dir(self, breakdown_dir: Path):
        """突合完了後、参照した内訳書フォルダを削除するか確認する"""
        if not messagebox.askyesno(
            "内訳書フォルダの削除",
            f"突合処理が完了したので、内訳フォルダを削除してよろしいですか?\n\n{breakdown_dir}",
        ):
            return
        # 突合で読み込んだDataFrameがopenpyxlのワークブックを間接的に参照して
        # ファイルハンドルを保持したままになっていないよう、削除前に手放す
        self.breakdown_df = None
        self.results = None

        try:
            _rmtree_with_retry(breakdown_dir)
        except Exception as e:
            messagebox.showerror(
                "削除エラー",
                f"フォルダの削除に失敗しました。\n"
                f"エクスプローラーでこのフォルダを開いていないか、\n"
                f"Excelなどでファイルが開かれていないか確認してください。\n\n{e}",
            )
            return
        self.folder_entry.delete(0, "end")
        self._set_status(f"内訳書フォルダを削除しました: {breakdown_dir}")

    def _expand_results_area(self):
        """突合実行後、貼り付けエリアを縮めて結果表示エリアを自動的に広げる"""
        try:
            total_height = self.main_paned.winfo_height()
            if total_height > 1:
                self.main_paned.sashpos(0, max(60, int(total_height * 0.1)))
        except Exception:
            pass

    def _print_current_tab(self):
        """現在表示中のタブの突合結果をHTMLに変換してブラウザの印刷ダイアログを開く。"""
        tab_name = self.tabview.get()
        pane = self.result_panes.get(tab_name)
        if pane is None:
            return

        # Treeview から行データを収集
        tree = pane.tree
        columns = tree["columns"]
        if not columns:
            messagebox.showinfo("印刷", "表示するデータがありません。先に突合を実行してください。")
            return

        # 色タグの定義
        tag_colors = {
            "match":    "#dff0d8",
            "mismatch": "#f8d7da",
            "nocode":   "#fff3cd",
        }

        # ヘッダー行
        header_cells = "".join(f"<th>{col}</th>" for col in columns)
        header_row = f"<tr>{header_cells}</tr>"

        # データ行
        data_rows = []
        for item_id in tree.get_children():
            tags = tree.item(item_id, "tags")
            bg = ""
            for tag in tags:
                if tag in tag_colors:
                    bg = f' style="background:{tag_colors[tag]}"'
                    break
            vals = tree.item(item_id, "values")
            cells = "".join(f"<td>{v}</td>" for v in vals)
            data_rows.append(f"<tr{bg}>{cells}</tr>")

        rows_html = "\n".join(data_rows)
        direction = DIRECTION_LABELS.get(tab_name, "")
        title_text = f"突合結果 — {tab_name}"
        subtitle_text = direction

        html = f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<title>{title_text}</title>
<style>
  body {{ font-family: "Meiryo", "MS Gothic", sans-serif; font-size: 11px; margin: 16px; }}
  h1   {{ font-size: 16px; margin-bottom: 2px; }}
  p    {{ font-size: 11px; color: #555; margin: 0 0 8px; }}
  table {{ border-collapse: collapse; width: 100%; }}
  th, td {{ border: 1px solid #aaa; padding: 3px 6px; white-space: nowrap; }}
  th {{ background: #e8e8e8; text-align: center; }}
  td {{ text-align: left; }}
  @media print {{
    @page {{
      margin: 10mm;
    }}
    body {{ margin: 0; }}
  }}
  .page-header {{
    text-align: center;
    font-size: 10px;
    color: #555;
    margin-bottom: 8px;
    padding-bottom: 4px;
    border-bottom: 1px solid #ccc;
  }}
  .page-footer {{
    text-align: center;
    font-size: 10px;
    color: #555;
    margin-top: 8px;
    padding-top: 4px;
    border-top: 1px solid #ccc;
  }}
  @media print {{
    .page-footer {{
      position: fixed;
      bottom: 0;
      left: 0;
      right: 0;
      border-top: 1px solid #ccc;
      background: white;
      padding: 4px 0;
    }}
  }}
</style>
<script>
  window.onload = function() {{ window.print(); }};
</script>
</head>
<body>
<div class="page-header">内訳書の達人のエクスポートデータ と KPの試算表データ を突合</div>
<h1>{title_text}</h1>
<p>{subtitle_text}</p>
<table>
<thead>{header_row}</thead>
<tbody>
{rows_html}
</tbody>
</table>
<div class="page-footer">内訳書の金額のみの簡易的なエラーチェック</div>
</body>
</html>"""

        # 一時ファイルに書き出してブラウザで開く
        try:
            with tempfile.NamedTemporaryFile(
                mode="w", suffix=".html", encoding="utf-8", delete=False
            ) as f:
                f.write(html)
                tmp_path = f.name
            webbrowser.open(f"file:///{tmp_path.replace(os.sep, '/')}")
        except Exception as e:
            messagebox.showerror("印刷エラー", f"印刷用HTMLの生成に失敗しました。\n{e}")

    def _set_status(self, text: str):
        self.status_label.configure(text=text)


if __name__ == "__main__":
    App().mainloop()
