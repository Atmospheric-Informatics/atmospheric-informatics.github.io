# Images / 画像

| Folder / フォルダ | Used for / 用途 | Listed in / 登録先 | Max size / 最大サイズ |
|---|---|---|---|
| `gallery/` | Gallery (home page: 6 newest; `gallery.html`: all) / ギャラリー（トップ：最新6枚、`gallery.html`：全件） | `data/gallery.xlsx` | 1024 px (+480 px thumbnails / サムネイル) |
| `photos/` | Member portraits / メンバー写真 | `data/members.xlsx` (Photo file name / 写真ファイル名) | 400 px |
| `research/` | Research-area figures / 研究テーマの図 | `data/research-areas.md` | 1280 px |

## Adding a gallery photo

1. Copy the photo into `assets/gallery/`. Any size is fine; `.jpg`, `.png` and iPhone `.heic` all work.
   Use a short file name with lowercase letters, numbers and hyphens, e.g. `msj-spring-2025.jpg`.
2. Open `data/gallery.xlsx` and add one row anywhere: file name, date (`YYYY-MM`) and captions in English and Japanese.
   Photos are sorted by date (newest first): the home page shows the 6 newest, `gallery.html` shows all, grouped by year.
3. Save, then double-click `preview-site.command` (or run `python3 scripts/build-offline.py`). The build
   - converts `.heic` / `.png` to `.jpg`, shrinks photos to the size limit above and makes thumbnails,
   - removes photo metadata (camera, date taken, GPS location) for privacy,
   - warns about rows whose file is missing and about photos that have no row yet.
4. Check the Gallery on the home page, then commit and push.

Only publish photos that everyone in them has agreed to. To hide a photo without deleting it, set "Show on website" to No.

## Adding a member portrait

1. Copy the portrait into `assets/photos/`, named after the person, e.g. `nakamura-koki.jpg`
   (square or 4:5, face centred).
2. In `data/members.xlsx`, write the file name in that person's "Photo file name" cell (the folder is added automatically).
3. Run the build as above. Members without a photo are shown with their initials.

## ギャラリー写真の追加

1. 写真を `assets/gallery/` にコピーします。サイズは自由で、`.jpg`・`.png`・iPhone の `.heic` に対応しています。
   ファイル名は半角小文字・数字・ハイフンで短く（例：`msj-spring-2025.jpg`）。
2. `data/gallery.xlsx` の任意の位置に1行追加します：ファイル名、日付（`YYYY-MM`）、英語・日本語のキャプション。
   写真は日付の新しい順に並び、トップページには最新6枚、`gallery.html` には年ごとに全件が表示されます。
3. 保存後、`preview-site.command` をダブルクリック（または `python3 scripts/build-offline.py` を実行）。ビルド時に
   - `.heic` / `.png` を `.jpg` に変換し、上表のサイズまで縮小してサムネイルを作成します。
   - プライバシー保護のため、撮影日時・機種・位置情報などのメタデータを削除します。
   - ファイルが見つからない行や、表に登録されていない写真があれば知らせます。
4. トップページのギャラリーを確認してから、コミット・プッシュします。

写っている全員の了承を得た写真のみ掲載してください。削除せずに非表示にするには「サイトに表示」を「非表示」にします。

## メンバー写真の追加

1. 写真を `assets/photos/` に本人の名前でコピーします（例：`nakamura-koki.jpg`。正方形または 4:5、顔を中央に）。
2. `data/members.xlsx` の本人の「写真ファイル名」欄にファイル名を入力します（フォルダ名は自動で補われます）。
3. 上と同様にビルドします。写真がないメンバーはイニシャルで表示されます。
