// 生産管理課（NP / ルート配置）用の設定。
// 既定値（index.html 内の DEPARTMENT_CONFIG）が生産管理課そのものなので、
// ここでは生産管理課だけに必要な項目のみ上書きする。
// 他部署はサブフォルダ（例 /legal/config.js）に各自の設定を置く。
window.DEPARTMENT_CONFIG_OVERRIDE = {
  // 月次AI分析用GAS（gas/ai-monthly-analyzer.gs をデプロイしたもの）。生産管理課だけで使う。
  // URL を入れると月次ダッシュボードに「AI分析」カードが出る。空なら非表示。
  aiAnalysisGasUrl: 'https://script.google.com/a/macros/horizon.co.jp/s/AKfycbx_vALcuIZVtAlN5oX4bFbBmcstz-M2HB45UXpSzUdRHPSBHRjeLCBshGbPZFchQcfj/exec',
  // 勤務ルール: 残業は 2026年11月期（2026/10/16〜）から15分単位に丸めず1分単位で数える（それより前の日は従来どおり15分単位で切り上げ）
  rules: { otExactFrom: '2026-10-16' },
  // 入力時の演出: 生産管理課の既定は ON・メガフィーバー・効果音（ドン・カッ）あり
  // （設定画面から端末ごとに変更でき、変更した端末ではその設定が優先される）
  inputFxDefault: true,
  inputFxMode: 'mega',
  taikoSoundDefault: true,
  // 全端末で1回だけ演出設定を上書き（id を変えると、もう一度だけ上書きされる）
  // Folio 取込の「中分類ごとの合計を 0.25h 単位に丸める」を全端末で1回だけ OFF にする（id を変えると、もう一度だけ上書き）
  // 月期の締め: 月末締め（当月1日〜月末。過去分も含めてすべて）。
  // otToggle=true でダッシュボードに「残業の締め 月末／15日」の切替ボタンを出す（残業の集計だけ・端末ごと）
  periodRule: { monthEnd: true, otToggle: true },
  // 残業時間の集計（月次・年次・KPI の合計／平均／グラフ）から外す担当者の初期値。
  // 実際の対象者は管理タブ「残業集計の対象者」で選び、Firebase マスタに保存される
  otExcludeAuthors: ['秋永'],
  folioRoundForce: { id: '2026-11-round-off', on: false },
  inputFxForce: { id: '2026-10-mega', on: true, mode: 'mega', sound: true },

  // Folio 連携（生産管理課だけ）。Folio の保存先 Firebase（folio-73ebf）から直接読む。
  // 2026/10/23 の Folio 移行でスプレッドシート＋GAS（v1）は廃止。この folio がある部署だけ
  // 「Folioから取込」・タスク早見表・ダッシュボードの Folio 実績が出る。
  // 日報中分類の対応は Folio の nippouMap/taskCd に保存。
  folio: {
    firebase: {
      apiKey:            'AIzaSyBLN5pxyLzFULeeCzV4dEUBAOZkMuLJBpA',
      authDomain:        'folio-73ebf.firebaseapp.com',
      projectId:         'folio-73ebf',
      messagingSenderId: '380142786013',
      appId:             '1:380142786013:web:cfff637333976eae445234'
    },
    mapCollection: 'nippouMap',
    mapDoc: 'taskCd'
  }
};
