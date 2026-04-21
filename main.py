import time
import sys
import traceback
import math
import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
import pandas as pd
from tkinterdnd2 import TkinterDnD, DND_FILES
from PIL import Image, ImageDraw, ImageTk, ImageFilter


def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        if hasattr(sys, '_MEIPASS'):
            base_path = sys._MEIPASS
        else:
            base_path = os.path.dirname(os.path.abspath(__file__))
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)


# ==========================================
# 📊 [데이터 분석] 핵심 비즈니스 로직
# ==========================================
KEYWORDS = ['창호', '방수', '단열', '도배', '장판', '타일', '위생도기', '싱크대', '지붕']
RENAME_MAPS = [
    {'신청연도':'기준연도', '이름':'성명', '주택종류':'주택유형', '대상지번':'통합주소'},
    {'지원년도':'기준연도', '수혜자명':'성명', '주민번호앞자리':'생년월일', '전화번호':'연락처', '주택구분':'주택유형', '주소지(지번)':'통합주소', '지급액(원)':'지원금액'},
    {'연도':'기준연도', '휴대폰':'연락처', '주택형태':'주택유형', '총지원금':'지원금액'}
]
DEPT_NAMES = ['A_주거환경개선과', 'B_도시재생과', 'C_건축기획과']
TARGET_COLS = ['기준연도', '출처부서', '성명', '생년월일', '연락처', '주택유형', '통합주소', '공사내용', '지원금액']

def load_file(path: str) -> pd.DataFrame:
    ext = Path(path).suffix.lower()
    if ext == '.csv':
        for enc in ['cp949', 'utf-8', 'euc-kr', 'utf-8-sig']:
            try:
                return pd.read_csv(path, dtype=str, encoding=enc)
            except UnicodeDecodeError:
                continue
        raise ValueError(f"인코딩 오류: {path}")
    else:
        return pd.read_excel(path, dtype=str)

def step1_load(files):
    return [load_file(f).drop_duplicates() for f in files]

def step2_merge_address(df):
    if all(c in df.columns for c in ['시군구', '본번', '부번', '상세주소(동호수)']):
        df['시군구'] = df['시군구'].fillna('').astype(str)
        df['본번'] = df['본번'].fillna('').astype(str).str.replace(r'\.0$', '', regex=True)
        df['부번'] = df['부번'].fillna('').astype(str).str.replace(r'\.0$', '', regex=True)
        df['상세주소(동호수)'] = df['상세주소(동호수)'].fillna('').astype(str)
        
        def _merge_addr_row(row):
            addr = f"{row['시군구']} {row['본번']}".strip()
            if row['부번'].strip():
                addr += f"-{row['부번']}"
            if row['상세주소(동호수)'].strip():
                addr += f" {row['상세주소(동호수)']}"
            return addr
        df['통합주소'] = df.apply(_merge_addr_row, axis=1)
    return df

def step3_standardize(dfs):
    merged_list = []
    
    # 템플릿의 고유 컬럼들을 기준으로 해당 부서 양식을 유추합니다 (파일 순서 무관)
    for df in dfs:
        best_match_idx = -1
        max_matches = 0
        df_cols = set(df.columns)
        
        for i, rmap in enumerate(RENAME_MAPS):
            matches = len(set(rmap.keys()).intersection(df_cols))
            if matches > max_matches:
                max_matches = matches
                best_match_idx = i
                
        if best_match_idx != -1 and max_matches > 0:
            rmap = RENAME_MAPS[best_match_idx]
            dname = DEPT_NAMES[best_match_idx]
        else:
            rmap = {}
            dname = "미상_부서"
            
        df = df.rename(columns=rmap)
        df['출처부서'] = dname
        for col in TARGET_COLS:
            if col not in df.columns:
                df[col] = ''
        merged_list.append(df[TARGET_COLS])
    return pd.concat(merged_list, ignore_index=True)

def step4_normalize(df):
    df = df.fillna('')
    df['성명'] = df['성명'].astype(str).str.replace(r'\s+', '', regex=True)
    df['연락처'] = df['연락처'].astype(str).str.replace(r'\D', '', regex=True)
    
    def _std_birth(val):
        num = re.sub(r'\D', '', str(val))
        if len(num) == 6:
            return ('20' if int(num[:2]) <= 25 else '19') + num
        return num
    
    df['생년월일'] = df['생년월일'].apply(_std_birth)
    df['통합주소'] = df['통합주소'].astype(str).str.replace(r'\s+', ' ', regex=True).str.strip()
    return df

def step5_find_duplicates(df):
    df['고유식별자(UID)'] = df['성명'] + '_' + df['생년월일']
    mask = df['생년월일'] == ''
    df.loc[mask, '고유식별자(UID)'] = df['성명'] + '_폰_' + df['연락처']
    df['지원금액_숫자'] = pd.to_numeric(df['지원금액'], errors='coerce').fillna(0)
    
    house_group = df.groupby(['고유식별자(UID)','성명','통합주소']).size().reset_index(name='지원횟수')
    suspects = house_group[house_group['지원횟수'] > 1]
    df_suspect = pd.merge(df, suspects[['고유식별자(UID)','통합주소']], on=['고유식별자(UID)','통합주소'], how='inner')
    df_suspect = df_suspect.sort_values(by=['고유식별자(UID)','통합주소','기준연도'])
    return df, df_suspect

def step6_verify_and_export(df_merged, df_suspect, output_path):
    def extract_kw(text):
        return set(kw for kw in KEYWORDS if kw in str(text))
    
    df_suspect = df_suspect.copy()
    df_suspect['공종_키워드'] = df_suspect['공사내용'].apply(extract_kw)
    summary = []
    
    for (uid, name, addr), group in df_suspect.groupby(['고유식별자(UID)','성명','통합주소']):
        all_kws = [kw for ks in group['공종_키워드'] for kw in ks]
        dup_kws = set(x for x in all_kws if all_kws.count(x) > 1)
        
        if dup_kws:
            status = '🚨 환수대상 (동일공종 중복)'
            reason = f"중복 공사: [{', '.join(dup_kws)}]"
        else:
            status = '✅ 정상수급 (다른공종 추가보수)'
            reason = '공사내용 중복 없음'
            
        summary.append({
            '검토결과': status, '검토내용': reason, '성명': name,
            '주택유형': group['주택유형'].iloc[0], '통합주소': addr,
            '수혜횟수': len(group),
            '관련부서_흐름': ' ➔ '.join(group['출처부서'].str.replace('_',' ')),
            '신청연도_흐름': ' ➔ '.join(group['기준연도'].astype(str)),
            '공사내용_흐름': ' ➔ '.join(group['공사내용']),
            '총수령액': group['지원금액_숫자'].sum(),
        })
        
    result_df = pd.DataFrame(summary)
    if not result_df.empty:
        result_df = result_df.sort_values(['검토결과','총수령액'], ascending=[True, False])
        result_df['총수령액'] = result_df['총수령액'].apply(lambda x: f"{int(x):,}원")
        
    target_keys = set(df_suspect['고유식별자(UID)'].astype(str) + '_' + df_suspect['통합주소'].astype(str))
    
    def highlight(row):
        key = str(row['고유식별자(UID)']) + '_' + str(row['통합주소'])
        color = 'background-color: #FFFF99' if key in target_keys else ''
        return [color] * len(row)
        
    styled = df_merged.style.apply(highlight, axis=1)
    
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        result_df.to_excel(writer, sheet_name='검토결과_요약', index=False)
        df_suspect.drop(columns=['공종_키워드'], errors='ignore').to_excel(writer, sheet_name='중복수급자_상세', index=False)
        styled.to_excel(writer, sheet_name='병합데이터', index=False)
        
        from openpyxl.styles import Font, Border, Side
        no_border = Border(left=Side(border_style=None), right=Side(border_style=None),
                           top=Side(border_style=None), bottom=Side(border_style=None))
                           
        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.border = no_border
            for col_cells in ws.columns:
                header_val = str(col_cells[0].value or '')
                col_letter = col_cells[0].column_letter
                if any(k in header_val for k in ['지원금액', '고유식별자', '지원금액_숫자']):
                    ws.column_dimensions[col_letter].hidden = True
                    continue
                max_len = max((sum(2 if ord(c) > 127 else 1 for c in str(cell.value or ''))
                               for cell in col_cells), default=0)
                ws.column_dimensions[col_letter].width = max_len + 2
                
    return result_df

def run_analysis(file_paths, progress_callback, done_callback, error_callback):
    try:
        output_dir = Path(file_paths[0]).parent
        output_path = output_dir / '보조금_중복수급_검토결과.xlsx'
        
        time.sleep(0.7)
        progress_callback(1, "부서별 데이터 로드 및 1차 중복 제거 중...")
        dfs = step1_load(file_paths)
        
        time.sleep(0.7)
        progress_callback(2, "C부서 주소 병합 처리 중...")
        dfs = [step2_merge_address(df) for df in dfs]
        
        time.sleep(0.7)
        progress_callback(3, "컬럼명 표준화 및 데이터 병합 중...")
        df_merged = step3_standardize(dfs)
        
        time.sleep(0.7)
        progress_callback(4, "핵심 식별 포맷 통일 중...")
        df_merged = step4_normalize(df_merged)
        
        time.sleep(0.7)
        progress_callback(5, "중복 의심 데이터 추출 중...")
        df_merged, df_suspect = step5_find_duplicates(df_merged)
        
        time.sleep(0.7)
        progress_callback(6, "공종 검증 및 엑셀 저장 중...")
        result_df = step6_verify_and_export(df_merged, df_suspect, str(output_path))

        
        done_callback(str(output_path), result_df)
    except Exception as e:
        error_callback(traceback.format_exc())

# ==========================================
# 🖥️ [GUI] 최종 완벽 정렬 UI
# ==========================================
class SubsidyCheckerApp(TkinterDnD.Tk):
    def __init__(self):
        super().__init__()
        self.title("보조사업 중복수급 검토 도우미")
        self.geometry("600x650")
        self.configure(bg="#F3F4F6")
        self.resizable(False, False)
        self.files = []
        self.output_path = ""
        self.current_percent = 0
        self.is_result_ready = False
        self.is_running = False
        self.btn_images = {}
        self.font_main = ("Noto Sans KR", 10)
        self.font_bold = ("Noto Sans KR", 11, "bold")
        
        # 배경 캐릭터 이미지 로드
        self.bg_img_raw = None
        self.bg_img_jujak_raw = None
        log_lines = []
        try:
            hachi_path = Path(resource_path("hachi.png"))
            if hachi_path.exists():
                self.bg_img_raw = Image.open(hachi_path).convert("RGBA")
                log_lines.append(f"SUCCESS: loaded hachi.png from {hachi_path}")
            else:
                log_lines.append(f"FAILED: hachi.png NOT FOUND at {hachi_path}")
                
            jujak_path = Path(resource_path("jujak.png"))
            if jujak_path.exists():
                self.bg_img_jujak_raw = Image.open(jujak_path).convert("RGBA")
                log_lines.append(f"SUCCESS: loaded jujak.png from {jujak_path}")
            else:
                log_lines.append(f"FAILED: jujak.png NOT FOUND at {jujak_path}")
        except Exception as e:
            log_lines.append(f"ERROR loading images: {str(e)}\n{traceback.format_exc()}")
        
        # 로그 파일 기록 (디버깅용)
        try:
            with open("image_load_log.txt", "w", encoding="utf-8") as f:
                f.write("\n".join(log_lines))
        except Exception:
            pass

        self.bg_photo = None
        self.bg_photo_jujak = None
        self.setup_ui()

    def setup_ui(self):
        header_frame = tk.Frame(self, bg="#F3F4F6")
        header_frame.pack(pady=(25, 10))
        tk.Label(header_frame, text="보조사업 중복수급 검토 도우미", 
                 font=("Noto Sans KR", 18, "bold"), bg="#F3F4F6", fg="#1F2937").pack()

        # 🎯 1. 드래그 앤 드롭 캔버스
        self.drop_canvas = tk.Canvas(self, bg="#F3F4F6", highlightthickness=0, height=200)
        self.drop_canvas.pack(padx=30, pady=10, fill=tk.X)
        self.drop_canvas.bind("<Configure>", self.on_drop_canvas_resize)
        
        self.drop_rect_id = self.drop_canvas.create_rectangle(0, 0, 0, 0, fill="#FFFFFF", outline="#A1A1AA", dash=(6, 4), width=2)
        self.icon_shadow_id = self.drop_canvas.create_text(0, 0, text="📁", font=("Segoe UI Emoji", 45), fill="#E5E7EB")
        self.icon_id = self.drop_canvas.create_text(0, 0, text="📁", font=("Segoe UI Emoji", 45), fill="#9CA3AF")
        self.main_text_id = self.drop_canvas.create_text(0, 0, text="Drag and drop files here", font=("Noto Sans KR", 13, "bold"), fill="#374151")

        self.drop_canvas.drop_target_register(DND_FILES)
        self.drop_canvas.dnd_bind('<<Drop>>', self.handle_drop)
        self.drop_canvas.bind("<Button-1>", self.open_file_dialog)

        # 🎯 2. 파일 목록 영역 (Canvas 기반으로 변경하여 완벽 정렬)
        self.list_canvas = tk.Canvas(self, bg="#F3F4F6", highlightthickness=0, height=96)
        self.list_canvas.pack(padx=30, pady=(5, 10), fill=tk.X)
        self.list_canvas.bind("<Configure>", self.on_list_canvas_resize)

        self.listbox = tk.Listbox(self.list_canvas, bg="#FFFFFF", fg="#374151", font=self.font_main, 
                                  selectbackground="#DBEAFE", selectforeground="#1E3A8A",
                                  bd=0, highlightthickness=0, height=4)
        
        # 🎯 3. 상단 액션 버튼 영역
        action_btn_frame = tk.Frame(self, bg="#F3F4F6")
        action_btn_frame.pack(pady=5)
        
        self.btn_clear_canvas = tk.Canvas(action_btn_frame, width=120, height=35, bg="#F3F4F6", highlightthickness=0)
        self.btn_clear_canvas.pack(side=tk.LEFT, padx=10)
        self.btn_clear_canvas.bind("<Button-1>", lambda e: self.clear_files())
        self.draw_action_button(self.btn_clear_canvas, "목록 초기화", 120, 35, "#6B7280", "#FFFFFF", state="active", has_shadow=True)

        self.btn_start_canvas = tk.Canvas(action_btn_frame, width=120, height=35, bg="#F3F4F6", highlightthickness=0)
        self.btn_start_canvas.pack(side=tk.LEFT, padx=10)
        self.btn_start_canvas.bind("<Button-1>", lambda e: self.start_analysis())
        self.draw_action_button(self.btn_start_canvas, "검토 시작", 120, 35, "#0172FE", "#FFFFFF", state="active", has_shadow=True)

        # 🎯 4. 진행바 영역
        prog_frame = tk.Frame(self, bg="#F3F4F6")
        prog_frame.pack(padx=30, pady=10, fill=tk.X)
        
        # 🎯 컨셉 2: 대시보드형 진행 정보 영역 (한 줄에 상태와 % 표시)
        prog_info_frame = tk.Frame(prog_frame, bg="#F3F4F6")
        prog_info_frame.pack(fill=tk.X, pady=(0, 5))
        
        self.lbl_status_msg = tk.Label(prog_info_frame, text="대기 중...", bg="#F3F4F6", fg="#4B5563", font=("Noto Sans KR", 10, "bold"))
        self.lbl_status_msg.pack(side=tk.LEFT)
        
        self.lbl_progress_text = tk.Label(prog_info_frame, text="0%", bg="#F3F4F6", fg="#4B5563", font=("Noto Sans KR", 10, "bold"))
        self.lbl_progress_text.pack(side=tk.RIGHT)
        
        # 🎯 진행바 (중앙 배치)
        self.prog_canvas = tk.Canvas(prog_frame, bg="#F3F4F6", highlightthickness=0, height=18)
        self.prog_canvas.pack(fill=tk.X)
        self.prog_canvas.bind("<Configure>", self.draw_progress_bar)

        # 🎯 5. 결과 보기 버튼
        self.btn_result_canvas = tk.Canvas(self, width=540, height=45, bg="#F3F4F6", highlightthickness=0)
        self.btn_result_canvas.pack(pady=(15, 10))
        self.btn_result_canvas.bind("<Button-1>", self.on_result_click)
        self.draw_action_button(self.btn_result_canvas, "결과 보기", 540, 45, state="disabled", has_shadow=True)

    # --- 🎯 [핵심] UI Drawing 함수들 (정렬 보강) ---
    def on_drop_canvas_resize(self, event):
        w, h = event.width, event.height
        self.drop_canvas.delete("all")
        
        # 🎨 2. 흰색 배경 및 기존 테두리와 중앙 요소 그리기
        # 먼저 배경을 흰색으로 채웁니다.
        self.drop_canvas.create_rectangle(2, 2, w-3, h-3, fill="#FFFFFF", outline="")
        
        # --- 배경 캐릭터 1: 해치 (우측 하단) ---
        if self.bg_img_raw:
            img_w, img_h = self.bg_img_raw.size
            ratio = (h * 0.9) / img_h
            new_w, new_h = int(img_w * ratio), int(img_h * ratio)
            if new_w > w * 0.7: # 해치는 화면의 40%를 넘지 않도록
                ratio = (w * 0.7) / img_w
                new_w, new_h = int(img_w * ratio), int(img_h * ratio)

            resized_img = self.bg_img_raw.resize((new_w, new_h), Image.LANCZOS)
            self.bg_photo = ImageTk.PhotoImage(resized_img)
            self.drop_canvas.create_image(w - 3, h - 3, image=self.bg_photo, anchor="se")

        # --- 배경 캐릭터 2: 주작 (좌측 상단) ---
        if self.bg_img_jujak_raw:
            img_w, img_h = self.bg_img_jujak_raw.size
            # 주작은 해치보다 약간 작게 (0.35배)
            ratio = (h * 0.6) / img_h
            new_w, new_h = int(img_w * ratio), int(img_h * ratio)
            
            resized_img = self.bg_img_jujak_raw.resize((new_w, new_h), Image.LANCZOS)
            self.bg_photo_jujak = ImageTk.PhotoImage(resized_img)
            # 우측으로 조금 이동하여 배치
            self.drop_canvas.create_image(30, 3, image=self.bg_photo_jujak, anchor="nw")

        # 점선 테두리는 이미지 위에 그립니다.
        self.drop_canvas.create_rectangle(2, 2, w-3, h-3, fill="", outline="#A1A1AA", dash=(6, 4), width=2)
        
        center_x, center_y = w / 2, h / 2
        
        # 📁 아이콘 강조 (크기 확대 및 블루 컬러 적용)
        self.drop_canvas.create_text(center_x + 3, center_y - 42, text="📁", font=("Segoe UI Emoji", 40), fill="#DBEAFE")
        self.drop_canvas.create_text(center_x, center_y - 45, text="📁", font=("Segoe UI Emoji", 40), fill="#0172FE")
        
        # ✍️ 텍스트 가독성 향상
        self.drop_canvas.create_text(center_x, center_y + 25, text="Drag and drop files here", 
                                     font=("Noto Sans KR", 15), fill="#1F2937")
        
        link_id = self.drop_canvas.create_text(center_x, center_y + 55, text="Or click to upload", 
                                               font=("Noto Sans KR", 10, "underline"), fill="#6B7280", tags="upload_link")
        
        # 👆 마우스 호버 시 커서 변경 (손 모양)
        self.drop_canvas.tag_bind("upload_link", "<Enter>", lambda e: self.drop_canvas.config(cursor="hand2"))
        self.drop_canvas.tag_bind("upload_link", "<Leave>", lambda e: self.drop_canvas.config(cursor=""))




    def on_list_canvas_resize(self, event):
        w, h = event.width, event.height
        self.list_canvas.delete("all")
        
        # 직각 실선 테두리 그리기
        self.list_canvas.create_rectangle(1, 1, w-1, h-1, fill="#FFFFFF", outline="#D1D5DB", width=1)
        
        # Listbox를 캔버스 안쪽에 배치 (테두리를 침범하지 않도록)
        self.list_canvas.create_window(2, 2, width=w-4, height=h-4, window=self.listbox, anchor="nw")
        
    def draw_progress_bar(self, event=None):
        self.prog_canvas.delete("all")
        w = self.prog_canvas.winfo_width()
        h = self.prog_canvas.winfo_height()
        if w < 10: return

        block_h, block_w, gap = h, h / 2, 3
        total_blocks = int(w / (block_w + gap))
        percent_val = max(0, self.current_percent)
        filled_blocks = int((percent_val / 100) * total_blocks)
        
        for i in range(total_blocks):
            fill_color = "#5AB2EF" if i < filled_blocks else "#E5E7EB"
            self.prog_canvas.create_rectangle(i * (block_w + gap), 0, i * (block_w + gap) + block_w, block_h, fill=fill_color, outline="")

    def get_button_image(self, w, h, fill_color, bg_color="#F3F4F6", has_shadow=False):
        key = f"{w}_{h}_{fill_color}_{bg_color}_{has_shadow}_rounded"
        if key in self.btn_images: return self.btn_images[key]
        
        scale = 4  # 고해상도 렌더링 배율 (안티앨리어싱)
        sw, sh = int(w * scale), int(h * scale)
        r = 10 * scale
        
        # 1. 고해상도로 투명 배경에 그리기
        img_hr = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
        
        if has_shadow:
            # 그림자 여백 확보 (3px)
            pad = 3 * scale
            btn_rect = (pad, pad, sw - pad - 1, sh - pad - 1)
            
            # 그림자 레이어 생성
            shadow_img = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
            shadow_draw = ImageDraw.Draw(shadow_img)
            # 그림자 오프셋 (아래로 2px, 오른쪽으로 1px)
            s_off_x, s_off_y = 1 * scale, 2 * scale
            s_rect = (btn_rect[0] + s_off_x, btn_rect[1] + s_off_y, btn_rect[2] + s_off_x, btn_rect[3] + s_off_y)
            shadow_draw.rounded_rectangle(s_rect, radius=r, fill=(0, 0, 0, 45))
            # 가우시안 블러 적용
            shadow_img = shadow_img.filter(ImageFilter.GaussianBlur(radius=2.5 * scale))
            img_hr.alpha_composite(shadow_img)
            
            # 버튼 본체 그리기
            ImageDraw.Draw(img_hr).rounded_rectangle(btn_rect, radius=r, fill=fill_color)
        else:
            # 그림자 없는 기본 버튼 (전체 영역 사용)
            ImageDraw.Draw(img_hr).rounded_rectangle((0, 0, sw-1, sh-1), radius=r, fill=fill_color)
        
        # 2. 고품질 리사이즈
        img_lr = img_hr.resize((int(w), int(h)), Image.LANCZOS)
        
        # 3. 배경색을 투명도(Alpha)가 포함된 RGBA로 생성
        bg_rgb = tuple(int(bg_color.lstrip('#')[i:i+2], 16) for i in (0, 2, 4))
        bg_img = Image.new("RGBA", (int(w), int(h)), bg_rgb + (255,))
        
        # 4. paste 대신 alpha_composite 사용 (반투명한 가장자리 픽셀을 부드럽게 섞어줌)
        bg_img.alpha_composite(img_lr)
        final_img = bg_img.convert("RGB")
        
        photo = ImageTk.PhotoImage(final_img)
        self.btn_images[key] = photo
        return photo

    def draw_action_button(self, canvas, text, w, h, active_bg="#3B82F6", active_fg="#FFFFFF", state="active", has_shadow=False):
        canvas.delete("all")
        bg_color, fg_color, cursor = (active_bg, active_fg, "hand2") if state == "active" else ("#E5E7EB", "#9CA3AF", "arrow")
        canvas.config(cursor=cursor)
        # 활성화 상태에서만 그림자 적용 가능하도록 설정
        btn_img = self.get_button_image(w, h, bg_color, has_shadow=(has_shadow and state=="active"))
        canvas.create_image(w/2, h/2, image=btn_img)
        canvas.create_text(w/2, h/2, text=text, font=("Noto Sans KR", 11, "bold"), fill=fg_color)
    
    # ----------------------------------------------------
    # 이벤트 핸들링
    # ----------------------------------------------------
    def on_result_click(self, event):
        if self.is_result_ready: self.open_result()

    def handle_drop(self, event):
        if self.is_running: return
        self.add_files(self.tk.splitlist(event.data))

    def open_file_dialog(self, event=None):
        if self.is_running: return
        files = filedialog.askopenfilenames(title="파일 선택", filetypes=[("Excel/CSV Files", "*.xlsx *.xls *.csv")])
        if files: self.add_files(files)

    def add_files(self, new_files):
        for f in new_files:
            if len(self.files) >= 3:
                messagebox.showwarning("파일 제한", "파일은 최대 3개까지 추가할 수 있습니다.")
                break
            if f not in self.files: self.files.append(f)
        self.update_listbox()

    def clear_files(self):
        if self.is_running: return
        self.files.clear()
        self.update_listbox()
        self.current_percent = 0
        self.lbl_progress_text.config(text="0%", fg="#4B5563")
        self.lbl_status_msg.config(text="대기 중...", fg="#4B5563")
        self.draw_progress_bar()

        self.is_result_ready = False
        self.draw_action_button(self.btn_result_canvas, "결과 보기", 540, 45, state="disabled", has_shadow=True)

    def update_listbox(self):
        self.listbox.delete(0, tk.END)
        for i, f in enumerate(self.files, 1):
            filename = Path(f).name
            self.listbox.insert(tk.END, f"  {i}. {filename}")

    def start_analysis(self):
        if self.is_running:
            messagebox.showinfo("안내", "현재 검토가 진행 중입니다.\n완료될 때까지 잠시만 기다려주세요.")
            return
        if len(self.files) < 2:
            messagebox.showwarning("경고", "최소 2개 이상의 파일이 필요합니다.")
            return

        self.is_running = True
        self.is_result_ready = False
        self.draw_action_button(self.btn_result_canvas, "결과 보기", 540, 45, state="disabled", has_shadow=True)
        
        self.current_percent = 0
        self.lbl_progress_text.config(text="0%", fg="#4B5563")
        self.draw_progress_bar()
        
        threading.Thread(target=run_analysis, 
                         args=(self.files, self.on_progress, self.on_done, self.on_error),
                         daemon=True).start()

    def on_progress(self, step, message):
        self.lbl_status_msg.config(text=message, fg="#4B5563")
        self.update_progress(int((step / 6) * 100))


    def update_progress(self, percent):
        self.current_percent = percent
        self.lbl_progress_text.config(text=f"{percent}%")
        self.draw_progress_bar()


    def on_done(self, output_path, result_df):
        self.output_path = output_path
        self.after(0, self.finish_ui)

    def finish_ui(self):
        self.is_running = False
        self.current_percent = 100
        self.lbl_progress_text.config(text="100%", fg="#4B5563")
        self.lbl_status_msg.config(text="검토 완료!", fg="#4B5563")
        self.draw_progress_bar()


        
        self.is_result_ready = True
        self.draw_action_button(self.btn_result_canvas, "결과 보기", 540, 45, "#0014AD", "#FFFFFF", state="active", has_shadow=True)

    def on_error(self, err_msg):
        self.is_running = False
        self.current_percent = -1 
        self.lbl_progress_text.config(text="ERROR", fg="#EF4444")
        self.draw_progress_bar()
        messagebox.showerror("실행 오류", f"분석 중 오류가 발생했습니다:\n\n{err_msg}")

    def open_result(self):
        if os.path.exists(self.output_path):
            os.startfile(self.output_path)
        else:
            messagebox.showerror("오류", "결과 파일을 찾을 수 없습니다.")

if __name__ == "__main__":
    try:
        app = SubsidyCheckerApp()
        app.mainloop()
    except Exception:
        with open("error_log.txt", "w", encoding="utf-8") as f:
            f.write(traceback.format_exc())
        print("프로그램 실행 중 치명적인 오류가 발생했습니다. error_log.txt를 확인해 주세요.")

