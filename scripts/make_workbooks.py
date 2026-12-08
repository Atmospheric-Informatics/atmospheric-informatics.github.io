"""Rebuild the Excel input files (members, projects, gallery, news) with readable bilingual headings.
Run from the repository root:  python3 scripts/make_workbooks.py members_vertical   (needs: pip install openpyxl)
Only needed to change the layout of the workbooks; day-to-day editing happens in Excel.

Row 1: column keys used by scripts/build-offline.py (hidden).
Row 2: readable heading "English\n日本語" shown to people.
Row 3+: data. Drop-down lists use readable "English｜日本語" values; the build maps them back to codes.
"""
import sys
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

DATA = 'data/'
COLORS = {'basic': '12213D', 'research': '2F6F9F', 'thesis': '3D7D6A', 'profile': '7A5A92',
          'alumni': 'A87B2C', 'admin': '8A94A6', 'funding': '2F6F9F', 'about': '3D7D6A'}
TINT = {'admin': 'F1F2F4'}
thin = Side(style='thin', color='E4E1D9')

CATEGORY = [('pi', 'Principal investigator｜研究室主宰者'), ('postdoc', 'Postdoctoral researcher｜博士研究員'),
            ('visit', 'Visiting researcher｜客員研究員'), ('phd', 'PhD student｜博士後期課程'),
            ('master', "Master's student｜博士前期課程（修士）"), ('ug', 'Undergraduate student｜学部生'), ('rs', 'Research student｜研究生（修士課程進学予定）'),
            ('as', 'Staff｜事務・技術職員'), ('alumni', 'Alumni｜修了生・卒業生')]
ROLE = [('pi', 'Principal investigator｜研究代表者'), ('co', 'Co-investigator｜研究分担者・共同研究')]
TYPE = [('kakenhi', 'JSPS KAKENHI｜科研費'), ('government', 'Government｜政府・公的機関'),
        ('international', 'International｜国際'), ('foundation', 'Foundation / society｜財団・学会'),
        ('industry', 'Industry｜産学連携'), ('other', 'Other｜その他')]
YESNO = [('TRUE', 'Yes｜表示'), ('FALSE', 'No｜非表示')]
CONSENT = [('TRUE', 'Yes｜同意する'), ('FALSE', 'No｜同意しない')]
DEGREE = [('B', 'B'), ('M', 'M'), ('D', 'D'), ('Postdoc', 'Postdoc')]


def read_rows(path, sheet):
    ws = load_workbook(path)[sheet]
    rows = [[c.value for c in r] for r in ws.iter_rows()]
    if rows and rows[0] and rows[0][0] == 'field':          # vertical layout: one column per person
        fields = [(i, r[0]) for i, r in enumerate(rows) if i > 0 and r[0]]
        people = []
        for c in range(3, max(len(r) for r in rows)):
            rec = {k: rows[i][c] if c < len(rows[i]) else None for i, k in fields}
            if any(v not in (None, '') for v in rec.values()):
                people.append(rec)
        return people
    keys = rows[0]
    filled = [v for v in rows[1] if v not in (None, '')] if len(rows) > 1 else []
    start = 2 if filled and all(isinstance(v, str) and '\n' in v for v in filled) else 1   # row 2 = headings
    return [dict(zip(keys, r)) for r in rows[start:] if any(v not in (None, '') for v in r)]


def to_label(choices, v):
    if v is None or v == '':
        return None
    if isinstance(v, bool):
        v = 'TRUE' if v else 'FALSE'
    for code, label in choices:
        if str(v).strip() == code or str(v).split('｜')[0].strip() == label.split('｜')[0]:
            return label
    return v


def write_sheet(wb, title, cols, rows, guide):
    """cols: (key, group, width, heading, note, choices or None, text_format)"""
    ws = wb.active
    ws.title = title
    ws.append([c[0] for c in cols])
    ws.append([c[3] for c in cols])
    for r in rows:
        vals = []
        for key, _, _, _, _, choices, _ in cols:
            v = r.get(key)
            if choices:
                v = to_label(choices, v)
            vals.append(v)
        ws.append(vals)
    ws.row_dimensions[1].hidden = True
    ws.row_dimensions[2].height = 46
    for i, (key, g, w, head, note, choices, textfmt) in enumerate(cols, 1):
        L = get_column_letter(i)
        ws.column_dimensions[L].width = w
        k = ws.cell(1, i)
        k.font = Font(color='8A94A6', size=8)
        h = ws.cell(2, i)
        h.font = Font(bold=True, color='FFFFFF')
        h.fill = PatternFill('solid', fgColor=COLORS[g])
        h.alignment = Alignment(wrap_text=True, vertical='center')
        if note:
            h.comment = Comment(note, 'Lab website')
            h.comment.width, h.comment.height = 340, 110
        for r in range(3, max(ws.max_row, 3) + 1):
            x = ws.cell(r, i)
            x.alignment = Alignment(wrap_text=True, vertical='top')
            x.border = Border(bottom=thin)
            if g in TINT:
                x.fill = PatternFill('solid', fgColor=TINT[g])
        if textfmt:
            for r in range(3, 503):
                ws[f'{L}{r}'].number_format = '@'
        if choices:
            dv = DataValidation(type='list', formula1='"' + ','.join(lbl for _, lbl in choices) + '"', allow_blank=True)
            dv.showErrorMessage = key not in ('degree',)
            ws.add_data_validation(dv)
            dv.add(f'{L}3:{L}502')
    ws.freeze_panes = 'B3'
    ws.auto_filter.ref = f"A2:{get_column_letter(len(cols))}{max(ws.max_row, 3)}"

    g = wb.create_sheet('Guide 説明')
    for row in guide:
        if row[0] == 'H':
            g.append(['', row[1], row[2]])
            for c in g[g.max_row]:
                c.font = Font(bold=True, color='FFFFFF')
                c.fill = PatternFill('solid', fgColor='12213D')
        else:
            g.append(list(row))
            g.cell(g.max_row, 1).font = Font(bold=True)
    for w, col in zip((26, 70, 70), 'ABC'):
        g.column_dimensions[col].width = w
    for row in g.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical='top')
    wb.move_sheet('Guide 説明', offset=-1)
    wb.active = 1


# ── members ────────────────────────────────────────────────────────────────
def members():
    rows = read_rows(DATA + 'members.xlsx', 'members')
    for r in rows:
        if isinstance(r.get('photo'), str) and r['photo'].startswith('assets/photos/'):
            r['photo'] = r['photo'][len('assets/photos/'):]
        if r.get('active') is None:
            r['active'] = 'TRUE'
    cols = [
        ('name_en', 'basic', 24, 'Name (English)\n氏名（英語）', 'FAMILY Given, e.g. NAKAMURA Koki\n姓は大文字（例：NAKAMURA Koki）', None, False),
        ('name_ja', 'basic', 18, 'Name (Japanese)\n氏名（日本語）', 'e.g. 中村 洸貴. Leave empty if none.\nなければ空欄', None, False),
        ('category', 'basic', 26, 'Group\n区分', 'Choose from the list.\nリストから選択', CATEGORY, False),
        ('enrolled', 'basic', 13, 'Entered (YYYY-MM)\n入学年月', 'Students: month you entered your current programme, e.g. 2025-04 or 2025-09 (undergraduates: university entrance). Your year (M1, M2 …) and graduation are calculated from this.\n学生：現在の課程の入学年月（学部生は大学入学）。学年と修了はここから自動計算。', None, True),
        ('finish', 'basic', 15, 'Finishes (YYYY-MM)\n修了予定年月', 'Only if different from the standard length (Bachelor 4 y, Master 2 y, PhD 3 y).\n標準年限（学部4年・修士2年・博士3年）と異なる場合のみ。', None, True),
        ('photo', 'basic', 20, 'Photo file name\n写真ファイル名', 'File in assets/photos/, e.g. nakamura-koki.jpg\nassets/photos/ 内のファイル名', None, False),
        ('research_area_en', 'research', 28, 'Research keywords (English)\n研究キーワード（英語）', 'A few keywords, e.g. AI; climate downscaling', None, False),
        ('research_area_ja', 'research', 24, 'Research keywords (Japanese)\n研究キーワード（日本語）', '例：AI、気候ダウンスケーリング', None, False),
        ('thesis_phd_en', 'thesis', 36, 'PhD thesis title (English)\n博士論文タイトル（英語）', None, None, False),
        ('thesis_phd_ja', 'thesis', 32, 'PhD thesis title (Japanese)\n博士論文タイトル（日本語）', None, None, False),
        ('thesis_master_en', 'thesis', 36, "Master's thesis title (English)\n修士論文タイトル（英語）", None, None, False),
        ('thesis_master_ja', 'thesis', 32, "Master's thesis title (Japanese)\n修士論文タイトル（日本語）", None, None, False),
        ('thesis_ug_en', 'thesis', 36, "Bachelor's thesis title (English)\n卒業論文タイトル（英語）", None, None, False),
        ('thesis_ug_ja', 'thesis', 32, "Bachelor's thesis title (Japanese)\n卒業論文タイトル（日本語）", None, None, False),
        ('personal_desc_en', 'profile', 32, 'Self-introduction (English)\n自己紹介（英語）', 'One sentence.', None, False),
        ('personal_desc_ja', 'profile', 30, 'Self-introduction (Japanese)\n自己紹介（日本語）', '一文で。', None, False),
        ('personal_page', 'profile', 28, 'Personal web page (URL)\n個人ページ（URL）', 'Optional: website, Google Scholar, GitHub …\n任意', None, False),
        ('graduated', 'alumni', 12, 'Graduated (year)\n修了年', 'Alumni only. Filled automatically for students; for staff/researchers write the year they left.\n修了生のみ。学生は自動。スタッフ・研究員は離任年を記入。', None, True),
        ('degree', 'alumni', 10, 'Degree\n学位', 'Alumni only: B, M or D (automatic for students).\n修了生のみ（学生は自動）。', DEGREE, False),
        ('now_en', 'alumni', 28, 'Current position (English)\n現在の所属（英語）', 'Alumni: where you work or study now, e.g. Japan Meteorological Agency', None, False),
        ('now_ja', 'alumni', 24, 'Current position (Japanese)\n現在の所属（日本語）', '修了生：現在の所属（例：気象庁）', None, False),
        ('sub_role_en', 'admin', 20, 'Job title (English)\n職名（英語）', 'Admin: e.g. Associate Professor', None, False),
        ('sub_role_ja', 'admin', 14, 'Job title (Japanese)\n職名（日本語）', '管理者：例：准教授', None, False),
        ('active', 'admin', 12, 'Show on website\nサイトに表示', 'Admin: No = hidden (the row is kept).\n管理者：非表示にしても行は残ります。', YESNO, False),
    ]
    guide = [
        ('H', 'For students: how to add or update yourself', '学生の皆さんへ：自分の情報の追加・更新方法'),
        ('1. Your row', 'New members add one row anywhere (e.g. at the bottom). The website sorts everyone automatically. Use the filter (▼) on "Group" to see only your group.', '新しいメンバーは任意の位置（例：最後）に1行追加してください。並び順はサイトで自動的に整います。「区分」のフィルター（▼）で自分のグループだけを表示できます。'),
        ('2. Coloured columns', 'Navy = basic, blue = research keywords, green = thesis, purple = profile, brown = alumni only. Grey columns are for the lab admin. Hover over a heading to see an example.', '紺＝基本情報、青＝研究キーワード、緑＝論文、紫＝自己紹介、茶＝修了生のみ。灰色は管理者用です。見出しにカーソルを合わせると記入例が表示されます。'),
        ('3. Year', 'Fill "Entered (YYYY-MM)". Your year (M1, M2 …) and graduation update automatically.', '「入学年月」を記入すると、学年と修了は自動で更新されます。'),
        ('4. English and Japanese', 'Write both if you can. Each language page shows only its own language; a thesis title with no Japanese version is shown in English.', 'できれば両方記入してください。各言語のページにはその言語のみ表示されます（論文タイトルは日本語がなければ英語で表示）。'),
        ('5. Photo', 'Put your photo (square or 4:5, face centred) in assets/photos/ as e.g. nakamura-koki.jpg and write the file name. No photo = initials are shown.', '写真（正方形または 4:5、顔を中央に）を assets/photos/ に nakamura-koki.jpg のような名前で置き、ファイル名を記入。写真がない場合はイニシャルを表示。'),
        ('6. Public', 'Everything here is published on the lab website. Leave out anything you do not want to share.', 'この内容はすべて研究室のウェブサイトで公開されます。公開したくない情報は記入しないでください。'),
        ('7. Labels', '★ Required = must fill. Recommended = please fill if it applies to you. Optional = only if you want. Automatic / Admin = leave empty.', '★ 必須＝必ず記入。推奨＝該当すれば記入。任意＝希望者のみ。自動・管理者＝空欄のままで構いません。'),
        ('', '', ''),
        ('H', 'Continuing and graduating', '進学・修了'),
        ('Going on (B → M → D)', 'Keep the same row: change "Group" and "Entered", and add the new thesis title. Earlier thesis titles stay and are shown.', '同じ行のまま「区分」と「入学年月」を更新し、新しい論文タイトルを追加。以前のタイトルも表示されます。'),
        ('Graduating', 'Nothing to move: after your programme ends you appear under Alumni automatically. Please fill "Current position".', '移動は不要です。修業年限を過ぎると自動で修了生に表示されます。「現在の所属」を記入してください。'),
        ('Staff / researchers', 'When leaving, set "Group" to Alumni and fill "Graduated (year)".', '離任時は「区分」を修了生にし、「修了年」を記入。'),
        ('', '', ''),
        ('H', 'Example (do not copy into the table)', '記入例（表にはコピーしないでください）'),
        ('Name', 'NAKAMURA Koki', '中村 洸貴'),
        ('Group / Entered', "Master's student / 2025-04", ''),
        ('Research students', 'Pre-master research students (研究生): choose "Research student". No year is calculated; set "Show on website" to No when they leave or move on to the Master\'s programme (then change Group).', '研究生は「Research student｜研究生」を選択。学年は計算されません。修士課程に進学したら「区分」を変更してください。'),
        ('Research keywords', 'AI; climate downscaling', 'AI、気候ダウンスケーリング'),
        ("Master's thesis", 'Exploring the Technological Possibility of AI-Based Climate Downscaling Using Convolutional Neural Networks', '畳み込みニューラルネットワークによる気候ダウンスケーリング手法の開拓'),
        ('Photo file name', 'nakamura-koki.jpg', ''),
        ('', '', ''),
        ('H', 'For the admin', '管理者向け'),
        ('Each April / September', 'Years and graduation update automatically. Add new students, then double-click preview-site.command and commit.', '学年と修了は自動更新。新入生を追加し、preview-site.command をダブルクリックしてコミット。'),
        ('Row 1', 'The hidden first row holds the column keys used by the website. Do not edit or delete it.', '非表示の1行目はサイトが使う列名です。編集・削除しないでください。'),
    ]
    wb = Workbook()
    write_sheet(wb, 'members', cols, rows, guide)
    wb.save(DATA + 'members.xlsx')
    print('members', len(rows))


# ── projects ───────────────────────────────────────────────────────────────
def projects():
    rows = read_rows(DATA + 'projects.xlsx', 'projects')
    cols = [
        ('title_en', 'basic', 46, 'Project title (English)\n研究課題名（英語）', None, None, False),
        ('title_ja', 'basic', 40, 'Project title (Japanese)\n研究課題名（日本語）', None, None, False),
        ('start', 'basic', 12, 'Start (YYYY-MM)\n開始年月', 'e.g. 2026-05', None, True),
        ('end', 'basic', 12, 'End (YYYY-MM)\n終了年月', 'e.g. 2028-03. Empty if open-ended.\n未定なら空欄', None, True),
        ('role', 'basic', 30, "Lab's role\n研究室の役割", 'Principal investigator = the lab leads; Co-investigator = the lab participates.\n研究代表者＝研究室が代表、研究分担者＝参画', ROLE, False),
        ('pi_en', 'funding', 24, 'Principal investigator (English)\n研究代表者（英語）', None, None, False),
        ('pi_ja', 'funding', 18, 'Principal investigator (Japanese)\n研究代表者（日本語）', None, None, False),
        ('funder_en', 'funding', 30, 'Funding organisation (English)\n資金配分機関（英語）', None, None, False),
        ('funder_ja', 'funding', 24, 'Funding organisation (Japanese)\n資金配分機関（日本語）', None, None, False),
        ('program_en', 'funding', 30, 'Programme / grant type (English)\n制度・研究種目（英語）', None, None, False),
        ('program_ja', 'funding', 24, 'Programme / grant type (Japanese)\n制度・研究種目（日本語）', None, None, False),
        ('type', 'funding', 26, 'Funding type\n資金の種類', 'Used for the colour label and filter.\n色分け・絞り込みに使用', TYPE, False),
        ('summary_en', 'about', 40, 'Short description (English)\n概要（英語）', 'Optional, 1–2 sentences.', None, False),
        ('summary_ja', 'about', 34, 'Short description (Japanese)\n概要（日本語）', '任意、1〜2文。', None, False),
        ('link', 'about', 30, 'Link (URL)\nリンク（URL）', 'Optional: KAKEN page, project website …', None, False),
        ('active', 'admin', 12, 'Show on website\nサイトに表示', None, YESNO, False),
    ]
    guide = [
        ('H', 'How to use', '使い方'),
        ('One row', 'One research project per row, anywhere in the table. The website sorts them (ongoing first, newest first) and marks ongoing / completed automatically from the dates.', '1行に1件の研究課題（位置は任意）。サイトで自動的に並べ替え（進行中→新しい順）、進行中・終了も日付から自動判定します。'),
        ('English and Japanese', 'Each language page shows only its own language where possible.', '各言語のページには、可能な限りその言語のみ表示されます。'),
        ('Funding amounts', 'Not published on the website.', '研究費の金額はサイトに掲載しません。'),
        ('After editing', 'Save, double-click preview-site.command, check, then commit.', '保存後、preview-site.command をダブルクリックして確認し、コミット。'),
        ('Row 1', 'The hidden first row holds the column keys used by the website. Do not edit or delete it.', '非表示の1行目はサイトが使う列名です。編集・削除しないでください。'),
    ]
    wb = Workbook()
    write_sheet(wb, 'projects', cols, rows, guide)
    wb.save(DATA + 'projects.xlsx')
    print('projects', len(rows))


# ── gallery ────────────────────────────────────────────────────────────────
def gallery():
    rows = read_rows(DATA + 'gallery.xlsx', 'gallery')
    cols = [
        ('photo', 'basic', 26, 'Photo file name\n写真ファイル名', 'File in assets/gallery/, e.g. msj-spring-2025.jpg\nassets/gallery/ 内のファイル名', None, False),
        ('date', 'basic', 12, 'Date (YYYY-MM)\n年月', 'e.g. 2025-06. Used to sort photos (newest first).\n例：2025-06。並び順に使用（新しい順）。', None, True),
        ('caption_en', 'about', 56, 'Caption (English)\nキャプション（英語）', 'One short sentence.', None, False),
        ('caption_ja', 'about', 44, 'Caption (Japanese)\nキャプション（日本語）', '短い一文。', None, False),
        ('active', 'admin', 12, 'Show on website\nサイトに表示', None, YESNO, False),
    ]
    guide = [
        ('H', 'How to add a photo', '写真の追加方法'),
        ('1. Copy', 'Copy the photo into assets/gallery/ (any size; .jpg, .png or iPhone .heic).', '写真を assets/gallery/ にコピー（サイズ自由。.jpg / .png / .heic 可）。'),
        ('2. Add a row', 'File name, date (YYYY-MM) and a caption in English and Japanese, anywhere in the table. Photos are sorted by date automatically (newest first); the home page shows the 6 newest, the Gallery page shows all by year. Always fill the date.', 'ファイル名、日付（YYYY-MM）、英語・日本語のキャプションを任意の位置に1行で記入。写真は日付の新しい順に自動で並びます（トップページは最新6枚、ギャラリーページは年ごとに全件）。日付は必ず記入してください。'),
        ('3. Build', 'Save, then double-click preview-site.command. Photos are converted to .jpg, reduced to 1024 px (thumbnails 480 px) and their metadata (camera, date, location) is removed.', '保存後、preview-site.command をダブルクリック。写真は .jpg に変換され、1024px（サムネイル 480px）に縮小、撮影日時・機種・位置情報などのメタデータは削除されます。'),
        ('Consent', 'Only publish photos that everyone in them has agreed to.', '写っている全員の了承を得た写真のみ掲載してください。'),
        ('Row 1', 'The hidden first row holds the column keys used by the website. Do not edit or delete it.', '非表示の1行目はサイトが使う列名です。編集・削除しないでください。'),
    ]
    wb = Workbook()
    write_sheet(wb, 'gallery', cols, rows, guide)
    wb.save(DATA + 'gallery.xlsx')
    print('gallery', len(rows))


# ── news ───────────────────────────────────────────────────────────────────
NEWS_TAG = [('IPCC', 'IPCC｜IPCC'), ('Award', 'Award｜受賞'), ('International', 'International｜国際連携'),
            ('Research', 'Research｜研究紹介'), ('Publication', 'Publication｜論文'), ('Conference', 'Conference｜学会発表'),
            ('Collaboration', 'Collaboration｜共同研究'), ('Open Source', 'Open source｜オープンソース'),
            ('Media', 'Media｜メディア'), ('Event', 'Event｜イベント'), ('Other', 'Other｜その他')]


def news():
    import csv
    rows = list(csv.DictReader(open(DATA + 'news.csv', encoding='utf-8-sig')))
    for r in rows:
        r['active'] = 'TRUE'
    cols = [
        ('date', 'basic', 13, 'Date (YYYY-MM-DD)\n日付', 'e.g. 2026-08-17. News is sorted by date (newest first).\n例：2026-08-17。日付の新しい順に表示。', None, True),
        ('tag', 'basic', 26, 'Type\n種類', 'Choose from the list (shown as a small label).\nリストから選択（小さなラベルとして表示）', NEWS_TAG, False),
        ('title', 'about', 56, 'Title (English)\nタイトル（英語）', 'Shown on the English page. Required.\n英語ページに表示（必須）', None, False),
        ('title_ja', 'about', 48, 'Title (Japanese)\nタイトル（日本語）', 'Shown on the Japanese page. Required.\n日本語ページに表示（必須）', None, False),
        ('link', 'funding', 34, 'Link to English article (URL)\n英語記事のリンク', 'Optional.\n任意', None, False),
        ('link_ja', 'funding', 34, 'Link to Japanese article (URL)\n日本語記事のリンク', 'Optional. If empty, the English link is used.\n任意。空欄の場合は英語のリンクを使用。', None, False),
        ('active', 'admin', 12, 'Show on website\nサイトに表示', None, YESNO, False),
    ]
    guide = [
        ('H', 'How to add news', 'お知らせの追加方法'),
        ('One row', 'One news item per row, anywhere in the table. The website sorts by date (newest first); the three newest also appear beside the title on the home page.', '1行に1件、任意の位置に追加。サイトでは日付の新しい順に並び、最新3件はトップページのタイトル横にも表示されます。'),
        ('Both languages', 'Fill both titles. An item without a Japanese title is not shown on the Japanese page (and vice versa).', '英語・日本語の両方のタイトルを記入。日本語タイトルがない項目は日本語ページに表示されません（逆も同様）。'),
        ('Links', 'Link each language to its own article when one exists (e.g. CCS news in English and Japanese).', '可能であれば各言語の記事にリンク（例：CCS ニュースの英語版・日本語版）。'),
        ('After editing', 'Save, double-click preview-site.command, check, then commit.', '保存後、preview-site.command をダブルクリックして確認し、コミット。'),
        ('Row 1', 'The hidden first row holds the column keys used by the website. Do not edit or delete it.', '非表示の1行目はサイトが使う列名です。編集・削除しないでください。'),
    ]
    wb = Workbook()
    write_sheet(wb, 'news', cols, rows, guide)
    wb.save(DATA + 'news.xlsx')
    print('news', len(rows))


# ── members, vertical form: one column per person ─────────────────────────────────────
def members_vertical():
    rows = read_rows(DATA + 'members.xlsx', 'members')
    for r in rows:
        if isinstance(r.get('photo'), str) and r['photo'].startswith('assets/photos/'):
            r['photo'] = r['photo'][len('assets/photos/'):]
        if r.get('active') in (None, ''):
            r['active'] = 'TRUE'
        if 'photo_consent' not in r:          # first run: people who already supplied a photo themselves
            r['photo_consent'] = 'TRUE' if r.get('photo') else None
    SECTIONS = [
        ('Basic information｜基本情報', 'basic', [
            ('name_en', 'Name (English)\n氏名（英語）', 'NAKAMURA Koki', 'FAMILY name in capitals, then given name.\n姓は大文字、名の順。', None),
            ('name_ja', 'Name (Japanese)\n氏名（日本語）', '中村 洸貴', 'Leave empty if none.\nなければ空欄。', None),
            ('category', 'Group\n区分', "Master's student｜博士前期課程（修士）", 'Choose from the list.\nリストから選択。', CATEGORY),
            ('enrolled', 'Entered (YYYY-MM)\n入学年月', '2025-04', 'Students only: month you entered your current programme. Your year (M1, M2 …) is calculated from this.\n学生のみ：現在の課程の入学年月。学年は自動計算。', None),
            ('finish', 'Finishes (YYYY-MM)\n修了予定年月', '', 'Only if different from the standard length (B 4 y, M 2 y, D 3 y).\n標準年限と異なる場合のみ。', None),
            ('photo', 'Photo file name\n写真ファイル名', 'nakamura-koki.jpg', 'Photo placed in assets/photos/ (square or 4:5).\nassets/photos/ に置いた写真。', None),
            ('photo_consent', 'Photo on website (consent)\n写真掲載の同意', 'Yes｜同意する', 'Voluntary. Your photo is shown only if this is Yes; otherwise your initials are shown. You can change it to No at any time.\n任意です。「同意する」の場合のみ写真を表示し、それ以外はイニシャルを表示します。いつでも「同意しない」に変更できます。', CONSENT),
        ]),
        ('Research｜研究', 'research', [
            ('research_area_en', 'Research keywords (English)\n研究キーワード（英語）', 'AI; climate downscaling', None, None),
            ('research_area_ja', 'Research keywords (Japanese)\n研究キーワード（日本語）', 'AI、気候ダウンスケーリング', None, None),
        ]),
        ('Thesis｜論文', 'thesis', [
            ('thesis_phd_en', 'PhD thesis title (English)\n博士論文タイトル（英語）', '', 'PhD students only.\n博士課程のみ。', None),
            ('thesis_phd_ja', 'PhD thesis title (Japanese)\n博士論文タイトル（日本語）', '', None, None),
            ('thesis_master_en', "Master's thesis title (English)\n修士論文タイトル（英語）", 'Exploring the Technological Possibility of AI-Based Climate Downscaling Using Convolutional Neural Networks', None, None),
            ('thesis_master_ja', "Master's thesis title (Japanese)\n修士論文タイトル（日本語）", '畳み込みニューラルネットワークによる気候ダウンスケーリング手法の開拓', None, None),
            ('thesis_ug_en', "Bachelor's thesis title (English)\n卒業論文タイトル（英語）", '', 'Keep earlier titles when you go on to Master / PhD.\n進学後も以前のタイトルは残してください。', None),
            ('thesis_ug_ja', "Bachelor's thesis title (Japanese)\n卒業論文タイトル（日本語）", '', None, None),
        ]),
        ('Profile｜自己紹介', 'profile', [
            ('personal_desc_en', 'Self-introduction (English)\n自己紹介（英語）', 'Working on AI for regional climate projections.', 'One sentence.\n一文で。', None),
            ('personal_desc_ja', 'Self-introduction (Japanese)\n自己紹介（日本語）', 'AIを用いた地域気候予測に取り組んでいます。', None, None),
            ('personal_page', 'Personal web page (URL)\n個人ページ（URL）', 'https://github.com/…', 'Optional.\n任意。', None),
        ]),
        ('After graduation｜修了後', 'alumni', [
            ('graduated', 'Graduated (year)\n修了年', '', 'Automatic for students. Staff/researchers: year they left.\n学生は自動。スタッフ・研究員は離任年。', None),
            ('degree', 'Degree\n学位', '', 'Automatic for students.\n学生は自動。', DEGREE),
            ('now_en', 'Current position (English)\n現在の所属（英語）', 'Japan Meteorological Agency', 'Fill in after you graduate.\n修了後に記入。', None),
            ('now_ja', 'Current position (Japanese)\n現在の所属（日本語）', '気象庁', None, None),
        ]),
        ('Admin only｜管理者用', 'admin', [
            ('sub_role_en', 'Job title (English)\n職名（英語）', 'Associate Professor', None, None),
            ('sub_role_ja', 'Job title (Japanese)\n職名（日本語）', '准教授', None, None),
            ('active', 'Show on website\nサイトに表示', 'Yes｜表示', None, YESNO),
        ]),
    ]
    LEVEL = {
        'name_en': 'req', 'category': 'req', 'enrolled': 'req_st',
        'name_ja': 'rec', 'research_area_en': 'rec', 'research_area_ja': 'rec', 'photo': 'opt', 'photo_consent': 'req_photo',
        'thesis_phd_en': 'rec_cur', 'thesis_phd_ja': 'rec_cur', 'thesis_master_en': 'rec_cur', 'thesis_master_ja': 'rec_cur',
        'thesis_ug_en': 'rec_cur', 'thesis_ug_ja': 'rec_cur',
        'finish': 'opt', 'personal_desc_en': 'opt', 'personal_desc_ja': 'opt', 'personal_page': 'opt', 'now_en': 'opt', 'now_ja': 'opt',
        'graduated': 'auto', 'degree': 'auto', 'sub_role_en': 'admin', 'sub_role_ja': 'admin', 'active': 'admin',
    }
    TAG = {'req': ('★ Required｜必須', 'C0392B'), 'req_st': ('★ Required for students｜学生は必須', 'C0392B'),
           'rec': ('Recommended｜推奨', '2F6F9F'), 'rec_cur': ('Recommended for your current programme｜在籍課程は推奨', '2F6F9F'),
           'req_photo': ('★ Required if you add a photo｜写真を載せる場合は必須', 'C0392B'),
           'opt': ('Optional｜任意', '8A94A6'), 'auto': ('Automatic｜自動', '8A94A6'), 'admin': ('Admin｜管理者', '8A94A6')}
    N_COLS = max(len(rows) + 25, 40)           # room for new members
    wb = Workbook()
    ws = wb.active
    ws.title = 'members'
    ws.append(['field', 'Field｜項目', 'Example｜記入例'] + [f'#{i + 1}' for i in range(N_COLS)])
    head_fill = PatternFill('solid', fgColor='12213D')
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF'); c.fill = head_fill; c.alignment = Alignment(horizontal='center', vertical='center')
    grey = Font(italic=True, color='8A94A6')
    for title, group, fields in SECTIONS:
        ws.append(['', title])
        r = ws.max_row
        for c in range(1, 4 + N_COLS):
            ws.cell(r, c).fill = PatternFill('solid', fgColor=COLORS[group])
        ws.cell(r, 2).font = Font(bold=True, color='FFFFFF')
        ws.row_dimensions[r].height = 20
        for key, label, example, note, choices in fields:
            vals = []
            for person in rows:
                v = person.get(key)
                if choices:
                    v = to_label(choices, v)
                vals.append(v)
            tag, color = TAG[LEVEL[key]]
            # English-only fields get English wording, Japanese-only fields Japanese wording.
            if key.endswith('_en') or key == 'personal_page':
                label, tag = label.split('\n')[0], tag.split('｜')[0]
                note = note.split('\n')[0] if note else note
            elif key.endswith('_ja'):
                label, tag = label.split('\n')[-1], ('★ ' if tag.startswith('★') else '') + tag.split('｜')[-1]
                note = note.split('\n')[-1] if note else note
            ws.append([key, None, example] + vals)
            r = ws.max_row
            from openpyxl.cell.rich_text import CellRichText, TextBlock
            from openpyxl.cell.text import InlineFont
            ws.cell(r, 2).value = CellRichText(TextBlock(InlineFont(b=True, color='12213D'), label + '\n'),
                                              TextBlock(InlineFont(sz=9, b=LEVEL[key].startswith('req'), color=color), tag))
            ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical='top')
            if note:
                ws.cell(r, 2).comment = Comment(note, 'Lab website')
                ws.cell(r, 2).comment.width, ws.cell(r, 2).comment.height = 320, 90
            ws.cell(r, 3).font = grey
            ws.cell(r, 3).alignment = Alignment(wrap_text=True, vertical='top')
            for c in range(4, 4 + N_COLS):
                x = ws.cell(r, c)
                x.alignment = Alignment(wrap_text=True, vertical='top')
                x.border = Border(bottom=thin, right=thin)
                if group in TINT:
                    x.fill = PatternFill('solid', fgColor=TINT[group])
                if key in ('enrolled', 'finish', 'graduated'):
                    x.number_format = '@'
            long = key.startswith('thesis') or key.startswith('personal_desc')
            ws.row_dimensions[r].height = 62 if long else 44
            if choices:
                dv = DataValidation(type='list', formula1='"' + ','.join(lbl for _, lbl in choices) + '"', allow_blank=True)
                dv.showErrorMessage = key != 'degree'
                ws.add_data_validation(dv)
                dv.add(f'D{r}:{get_column_letter(3 + N_COLS)}{r}')
    ws.column_dimensions['A'].hidden = True
    ws.column_dimensions['B'].width = 30
    ws.column_dimensions['C'].width = 30
    for c in range(4, 4 + N_COLS):
        ws.column_dimensions[get_column_letter(c)].width = 30
    ws.freeze_panes = 'D2'
    guide = [
        ('H', 'For students: how to add or update yourself', '学生の皆さんへ：自分の情報の追加・更新方法'),
        ('1. Your column', 'Each person has one column. New members: type in the first empty column (#13, #14 …). The website sorts everyone automatically.', '1人につき1列です。新しいメンバーは最初の空いている列（#13、#14 …）に記入してください。並び順はサイトで自動的に整います。'),
        ('2. Read down', 'Fill your column from top to bottom. The grey "Example" column shows what to write. Leave a cell empty if it does not apply.', '自分の列を上から順に記入してください。灰色の「記入例」列が参考になります。該当しない項目は空欄で構いません。'),
        ('3. Year', 'Fill "Entered (YYYY-MM)". Your year (M1, M2 …) and graduation update automatically.', '「入学年月」を記入すると、学年と修了は自動で更新されます。'),
        ('4. English and Japanese', 'Write both if you can. Each language page shows only its own language; a thesis title with no Japanese version is shown in English.', 'できれば両方記入してください。各言語のページにはその言語のみ表示されます（論文タイトルは日本語がなければ英語で表示）。'),
        ('5. Photo (voluntary)', 'A photo is optional. If you want one: put it (square or 4:5, face centred) in assets/photos/ as e.g. nakamura-koki.jpg, write the file name, and set "Photo on website (consent)" to Yes. Without consent your initials are shown. You can withdraw at any time by choosing No.', '写真の掲載は任意です。希望する場合は、写真（正方形または 4:5、顔を中央に）を assets/photos/ に nakamura-koki.jpg のような名前で置き、ファイル名を記入して「写真掲載の同意」を「同意する」にしてください。同意がない場合はイニシャルを表示します。「同意しない」に変更すれば、いつでも取り下げられます。'),
        ('6. Public', 'Everything here is published on the lab website. Leave out anything you do not want to share.', 'この内容はすべて研究室のウェブサイトで公開されます。公開したくない情報は記入しないでください。'),
        ('', '', ''),
        ('H', 'Continuing and graduating', '進学・修了'),
        ('Going on (B → M → D)', 'Keep the same column: change "Group" and "Entered", and add the new thesis title. Earlier titles stay and are shown.', '同じ列のまま「区分」と「入学年月」を更新し、新しい論文タイトルを追加。以前のタイトルも表示されます。'),
        ('Graduating', 'Nothing to move: after your programme ends you appear under Alumni automatically. Please fill "Current position".', '移動は不要です。修業年限を過ぎると自動で修了生に表示されます。「現在の所属」を記入してください。'),
        ('Research students (研究生)', 'Choose "Research student". When you enter the Master\'s programme, change "Group" and fill "Entered".', '「Research student｜研究生」を選択。修士課程に進学したら「区分」と「入学年月」を更新してください。'),
        ('', '', ''),
        ('H', 'For the admin', '管理者向け'),
        ('Each April / September', 'Years and graduation update automatically. Check new columns, then double-click preview-site.command and commit.', '学年と修了は自動更新。新しい列を確認し、preview-site.command をダブルクリックしてコミット。'),
        ('Column A', 'The hidden column A holds the field keys used by the website. Do not edit or delete it.', '非表示の A 列はサイトが使う項目名です。編集・削除しないでください。'),
    ]
    g = wb.create_sheet('Guide 説明')
    for row in guide:
        if row[0] == 'H':
            g.append(['', row[1], row[2]])
            for c in g[g.max_row]:
                c.font = Font(bold=True, color='FFFFFF'); c.fill = head_fill
        else:
            g.append(list(row)); g.cell(g.max_row, 1).font = Font(bold=True)
    for w_, col in zip((26, 70, 70), 'ABC'):
        g.column_dimensions[col].width = w_
    for row in g.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical='top')
    wb.move_sheet('Guide 説明', offset=-1)
    wb.active = 1
    wb.save(DATA + 'members.xlsx')
    print('members (vertical)', len(rows))


if __name__ == '__main__':
    for name in sys.argv[1:] or ['members', 'projects', 'gallery', 'news']:
        globals()[name]()
