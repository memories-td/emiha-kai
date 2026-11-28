# クレドの振り返りアンケート

医療法人えみは会（加藤総合歯科・矯正歯科／えみは総合歯科 大阪梅田院）のスタッフ向けアンケート。

- 公開URL：https://emiha-credo.vercel.app
- `index.html` 1ファイルで完結（ロゴの画像はファイル内に埋め込み）
- 回答の保存先：医院アカウント（katoudental2686）のスプレッドシート「クレドの振り返りアンケート 回答」の「回答」シート
  - https://docs.google.com/spreadsheets/d/19WwSY4ZU0ZmhIvWfpkj8qTjzHnLht-bs23bvDWWd96Q/edit
  - 受け取りはスプシに付けた Apps Script（控えは `apps-script/Code.gs`）。「アンケートを完了する」でスプシに送れたら完了画面に進む
- 右上の「For Admin」は回答結果のDB画面へのリンク（制作予定）
- Vercel：医院アカウント（katoudental2686）のプロジェクト emiha-credo。公開は `credo-survey` フォルダで `npx vercel deploy --prod --yes`（医院のVercelでログインしたCLIで）
