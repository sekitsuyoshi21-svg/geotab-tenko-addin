/* ドライバー安全レポート — MyGeotab Add-in
 * 前日の運転データを本人の過去7日平均と比較し、定型コメント付きの点呼用一覧を作る。
 * ファイル名(tenkoReport.html)と geotab.addin.tenkoReport の名前は一致させること。
 */
(function () {
  'use strict';

  window.geotab = window.geotab || {};
  geotab.addin = geotab.addin || {};

  // ===== 設定（運用に合わせて変更） =====================================
  var CONFIG = {
    baselineDays: 7,          // 比較対象：前日より前の何日間か
    // ヒートマップダッシュボード（別のAdd-In）を開くときの画面名と、条件を渡すときのキー
    // 画面名は、ヒートマップダッシュボードを開いたときのアドレスの「#」の後ろ（「,」より前）
    heatmap: { page: 'addin-camera_safety_dashboard-cameraSafety', handoffKey: 'j21:handoff:heatmap' },
    // 安全スコア：ヒートマップダッシュボードと同じ計算。
    //  危険度の高い警報（重大）と速度超過を重み付きで数え（脇見は2秒以上を1回につき1）、100kmあたりの点数 r から 100 × e^(−r/20)。走行が50km未満なら50kmとして計算。
    //  警報の種類はルール名で判定（ヒートマップダッシュボードの一覧と同じ並び・同じ言葉。上から順に当てはめる）。
    //  モービルアイ（ME）の警報と、急ブレーキ・速度超過などの標準ルールはスコアに入れない
    score: {
      minKm: 50,
      knownRules: { RuleHarshBrakingId: 1, RuleJackrabbitStartsId: 1, RuleHarshCorneringId: 1, RuleSeatbeltId: 1, RulePostedSpeedingId: 1 },
      types: [
        { sev: 'info', w: 0, re: /cover\s*removed|カバー/i },
        { sev: 'info', w: 0, re: /obstruct|車内.*(遮|ふさ)|遮断/i },
        { sev: 'info', w: 0, re: /road.*adjust|adjustment\s*required|調整推奨|調整が必要/i },
        { sev: 'info', w: 0, re: /dismount|camera\s*removed|取り外し|取外し/i },
        { sev: 'info', w: 0, re: /camera\s*(blocked|covered|tamper)|遮/i },
        { sev: 'crit', w: 5, label: '衝突警告', re: /near\s*collision|forward\s*collision|ニア.*衝突|衝突.*(警告|寸前|回避|注意)|前方衝突|追突/i },
        { sev: 'crit', w: 8, label: '衝突検知', re: /collision|crash|accident|衝突|事故|衝撃/i },
        { sev: 'crit', w: 5, label: 'スマホ使用', re: /phone|cell|携帯|スマホ|通話/i },
        { sev: 'crit', w: 4, label: '視線下向き', re: /look(ing)?\s*down|head\s*down|gaze\s*down|eyes?\s*down|視線.*下|下向き/i },
        // 脇見：2秒未満は数えず（安全確認の短い視線を除く）、2秒以上を1回につき減点1（回数の上限なし）
        { sev: 'crit', w: 1, minSec: 2, label: '脇見', re: /distract|inattent|脇見|わき見|よそ見/i },
        { sev: 'warn', w: 2, re: /yawn|あくび/i },
        { sev: 'crit', w: 5, label: '居眠り・疲労', re: /fatigue|drows|居眠り|眠気|疲労/i },
        // ここから下は「注意」。速度超過（score: true）だけスコアに入れる。ほかは並び順をそろえるためだけに置いている
        { sev: 'warn', w: 0, re: /tailgat|close\s*follow|following\s*distance|車間/i },
        { sev: 'warn', w: 0, re: /seat\s*belt|シートベルト/i },
        { sev: 'warn', w: 0, re: /rolling\s*stop|stop\s*sign|一時停止/i },
        { sev: 'warn', w: 0, re: /lane|straddl|車線|はみ出/i },
        { sev: 'warn', w: 0, re: /harsh\s*brak|hard\s*brak|急ブレーキ|急制動|急減速/i },
        { sev: 'warn', w: 0, re: /harsh\s*accel|hard\s*accel|jackrabbit|急加速|急発進/i },
        { sev: 'warn', w: 0, re: /corner|急ハンドル|急旋回|急カーブ/i },
        { sev: 'warn', w: 0, re: /speed\s*(limit\s*)?sign|traffic\s*sign|速度標識|標識/i },
        { sev: 'warn', w: 2, score: true, label: '速度超過', re: /speed|速度超過|スピード/i }
      ],
      speedRuleId: 'RulePostedSpeedingId',   // 標準の速度超過ルール（名前に関係なく速度超過としてスコアに入れる）
      // 判定とコメントへの反映（ヒートマップダッシュボードの色分けと同じ：okScore 以上＝緑、lowScore 以上＝黄、未満＝赤）
      //  注意：前日のスコアが黄または赤（okScore 点未満）
      //  改善：普段（7日間）は黄または赤だったのが、前日は緑（okScore 点以上）
      lowScore: 60, okScore: 80,
      // 一覧の「スコア減点の警報」の列に出す種類（label は上の types の label と同じにする。スマホ使用・速度超過は別の列があるので出さない）
      cols: [
        { label: '衝突警告', short: '衝突警告' },
        { label: '衝突検知', short: '衝突検知' },
        { label: '視線下向き', short: '視線下向き' },
        { label: '脇見', short: '脇見' },
        { label: '居眠り・疲労', short: '居眠り' }
      ],
      warnComment: '安全スコアが{day}点でした（{days}日間は{base}）。前日は安全スコアを下げる警報（{detail}）が出ています。運転中の注意力や体調について確認しましょう。',
      betterComment: '安全スコアが{base}から{day}点に上がりました。スコアを下げる警報が減っています。この調子で続けましょう。',
      noteComment: '前日は安全スコアを下げる警報（{detail}）がありました（安全スコア{day}点）。'
    },
    // 燃費：車両の「燃料使用量の累計（Device total fuel）」の、日の変わり目ごとの値の差を1日の使用量にする
    fuel: { diagId: 'DiagnosticDeviceTotalFuelId', maxKmPerL: 60, chunk: 300 },
    // 月次レポート
    //  odometerIds：オドメーター（ODO）の値を取るデータ。上から順に、値があるものを使う
    //   （DiagnosticOdometerAdjustmentId＝MyGeotab の車両画面と同じ「補正後」の値、DiagnosticOdometerId＝車両から読んだ値。単位はm）
    monthly: { maxDays: 31, odometerIds: ['DiagnosticOdometerAdjustmentId', 'DiagnosticOdometerId'], topN: 5 },
    // 運転手教育用レポート（月次レポートの「様式：運転手教育用（A4）」。ドライバーに渡すA4縦1枚のフィードバック）
    //  company：左上に出す会社名（空にすると出さない）
    //  rows：表に出す順番（ルールが決まっていない項目は出さない）。drive＝連続運転（休憩不足）、me＝モービルアイの合計、fuel＝燃費
    //  weight：「改善してほしい点」に選ぶ優先度（大きいほど優先。回数が0の項目は選ばない）
    //  zeroGood：0件だった時に「良かった点」に挙げる項目
    edu: {
      company: 'J21 Mobility',
      rows: ['brake', 'accel', 'corner', 'speed', 'belt', 'idle', 'tailgate', 'phone', 'smoke', 'stop', 'drive', 'me', 'fuel'],
      zeroGood: ['phone', 'belt', 'smoke', 'stop', 'speed'],
      // 良かった点：改善してほしい点 ＝ 7:3。良かった点は最大5つ、改善してほしい点は1つに絞る
      praiseCount: 5,
      items: {
        brake:    { metric: '100km当たりの発生回数', weight: 5, title: '急ブレーキを減らしましょう。', body: '前方をよく見て車間距離を十分にとり、早めのアクセルオフ・ゆるやかなブレーキを心がけてください。' },
        accel:    { metric: '100km当たりの発生回数', weight: 4, title: '発進・加速をおだやかにしましょう。', body: '発進はゆっくりと、アクセルはじわっと踏み込みましょう。燃費の改善にもつながります。' },
        corner:   { metric: '100km当たりの発生回数', weight: 5, title: 'カーブ・交差点の手前で十分に減速しましょう。', body: '曲がる前にしっかり減速し、ハンドルはゆっくり操作してください。荷崩れの防止にもなります。' },
        speed:    { metric: '発生回数・継続時間', weight: 7, title: '制限速度を守りましょう。', body: '時間に余裕を持った運行を心がけ、制限速度の標識をよく確認してください。' },
        belt:     { metric: '未着用の検知回数', weight: 9, title: 'シートベルトを必ず着用しましょう。', body: '短い距離の移動でも、発進前に必ずシートベルトを着用してください。' },
        idle:     { metric: '累計時間（運転時間比）', weight: 3, title: '不要なアイドリングを控えましょう。', body: '荷待ち・休憩などで停車する時は、エンジンを止めましょう。燃料の節約になります。' },
        tailgate: { metric: '発生回数', weight: 7, title: '車間距離を十分にとりましょう。', body: '前の車との車間は「3秒以上」を目安に。急ブレーキや追突の防止になります。' },
        phone:    { metric: '運転中の操作の検知回数', weight: 10, title: '運転中はスマホを操作しないようにしましょう。', body: '通話・操作は必ず安全な場所に停車してから。運転中は手に持たないことを徹底してください。' },
        smoke:    { metric: '運転中の検知回数', weight: 8, title: '運転中の喫煙はやめましょう。', body: '喫煙は休憩中に、停車してからにしてください。' },
        stop:     { metric: '未実施の検知回数', weight: 9, title: '一時停止の未実施をゼロにしましょう。', body: '交差点・建物の出入口では、標識と周囲の安全確認を徹底し、確実な一時停止を実施してください。' },
        drive:    { label: '連続運転', metric: '{h}超の日数（休憩不足）', weight: 7, title: '{h}ごとに休憩をとりましょう。', body: '連続運転は{h}まで。{h}ごとに合計{brk}分以上（1回{unit}分以上）の休憩をとってください。' },
        me:       { label: 'モービルアイ警報', metric: '追突・車間・車線・歩行者', weight: 3, title: 'モービルアイの警報を減らしましょう。', body: '前方の車・歩行者との距離を保ち、車線の中央を走るよう意識してください。' },
        fuel:     { label: '燃費', metric: '走行距離÷燃料消費量' }
      },
      fuelTips: ['発進はやさしく、一定の速度で走行する（急加速を避ける）', '前方をよく見て、早めの減速でブレーキ回数を減らす', '不要なアイドリングを控える（待機時はエンジンOFFを検討）']
    },
    // 輸送回数：「拠点（センター）を出て、配送して、拠点に戻る」を1回と数える。
    //  拠点は、ゾーンを使わずに走行記録から車両ごとに自動で見つける（夜に車両が止まっている場所＝毎日最後に止まった場所で一番多いところ）
    //  baseRadiusM：拠点から何m以内に止まったら「拠点に戻った」とみなすか
    //  minAwayKm：拠点を出てから戻るまでに、これ以上走った時だけ1回と数える（構内の移動や近くの給油などを除く）
    //  gridDeg：拠点を見つける時に、止まった場所をまとめる網目の大きさ（0.002度＝約200m）
    //  center：センターを決めておく。groupName を名前に含むグループ（とその下のグループ）の車両だけ、拠点をここにする
    //   （それ以外の車両は、車両ごとに自動で見つけた場所）。address から MyGeotab の住所検索で位置を求める。
    //   位置を直接決める時は lat・lon に数字を入れる（例：lat: 35.08, lon: 136.85）。センターを使わない時は address を '' にする
    //   radiusM：センターから何m以内に止まったら「センターに戻った」とみなすか（敷地が広いので少し大きめ）
    runs: { baseRadiusM: 300, minAwayKm: 10, gridDeg: 0.002, minNights: 2,
      center: { groupName: '三井物産流通', name: '名古屋センター', address: '愛知県名古屋市港区空見町3-2', lat: null, lon: null, radiusM: 500 } },
    minDistanceKm: 20,        // 前日の走行距離がこれ未満なら「参考」扱い
    thresholds: {
      upRatio: 1.5,           // 前日の発生率が平均の1.5倍以上 → 増加
      downRatio: 0.5,         // 前日の発生率が平均の0.5倍以下 → 減少
      minCount: 2             // 増減と判定する最低回数（偶発的な1回を除外）
    },
    // 一覧の列の見出しの定義（マウスを乗せると出る説明と、表の下の「各項目の定義」に使う）
    defs: {
      brake:    '強いブレーキで急に減速した回数',
      accel:    '急な発進・急な加速をした回数',
      corner:   'カーブや交差点で急にハンドルを切った（横向きの強い力がかかった）回数',
      speed:    '制限速度を超えて走った回数',
      stop:     '一時停止が必要な場所で、止まらずに通過した回数',
      tailgate: '前の車との車間距離が近すぎた回数',
      belt:     'シートベルトを締めずに走った回数',
      phone:    '運転中にスマホ・携帯電話を使った回数',
      smoke:    '運転中にたばこを吸った回数',
      idle:     'エンジンをかけたまま停車していた（アイドリング）回数'
    },
    // ルールIDは MyGeotab の「ルール」設定に合わせて確認・変更してください
    // hint：ルールのプルダウンに候補として出す、ルール名のキーワード
    categories: [
      { key: 'brake', label: '急ブレーキ', ruleIds: ['RuleHarshBrakingId'],     hint: /ブレーキ|制動|減速|brak|decel/i },
      { key: 'accel', label: '急加速',     ruleIds: ['RuleJackrabbitStartsId'], hint: /加速|発進|accel|jackrabbit/i },
      { key: 'corner', label: '急旋回',    ruleIds: ['RuleHarshCorneringId'],   hint: /旋回|ハンドル|カーブ|corner/i },
      { key: 'speed', label: '速度超過',   ruleIds: ['RulePostedSpeedingId'],   hint: /速度|スピード|speed/i },
      // ここから下のカメラの警報（ruleIds が空）は、名前が「ME…」でなく hint に合うルールを自動で全部使う
      // （例：「スマホ使用」と「Cell Phone Use」があれば合算）。プルダウンで1つに決めることもできる
      { key: 'stop',  label: '一時停止', ruleIds: [], hint: /一時停止|rolling\s*stop|stop\s*sign/i },
      { key: 'tailgate', label: '車間距離不足', ruleIds: [], hint: /車間|tailgat|following\s*distance|close\s*follow/i },
      { key: 'belt',  label: 'シートベルト', ruleIds: ['RuleSeatbeltId'], hint: /シートベルト|seat\s*belt/i },
      { key: 'phone', label: 'スマホ',     ruleIds: [], hint: /スマホ|携帯|通話|phone/i },
      { key: 'smoke', label: '喫煙',       ruleIds: [], hint: /喫煙|たばこ|タバコ|煙草|smok|cigar/i },
      { key: 'idle',  label: 'アイドリング', ruleIds: ['RuleIdlingId'],       hint: /アイドリング|idl/i },
      // モービルアイ（group: 'me'）。ruleIds を空にしておくと、名前が「ME…」で hint に合うルールを自動で全部使う
      // （例：ME車線逸脱警報-右 と ME車線逸脱警報-左 を合算）
      { key: 'fcw', label: 'ME追突警報',   short: '追突',     group: 'me', ruleIds: [], hint: /追突|前方衝突|forward\s*collision|fcw/i },
      { key: 'hmw', label: 'ME車間警報',   short: '車間',     group: 'me', ruleIds: [], hint: /車間|headway|hmw/i },
      { key: 'ldw', label: 'ME車線逸脱',   short: '車線逸脱', group: 'me', ruleIds: [], hint: /車線|lane|ldw/i },
      { key: 'pcw', label: 'ME歩行者警報', short: '歩行者',   group: 'me', ruleIds: [], hint: /歩行者|pedestrian|pcw/i },
      // Mobileye Shield+（車両の後方左右の死角にいる歩行者・自転車の警報）。
      //   PCW L_REAR BACK / PCW R_REAR BACK（歩行者・自転車との衝突警告）、PDZ L_REAR BACK / PDZ R_REAR BACK（危険ゾーンに歩行者・自転車）
      //   のように、名前が shieldRule に合うルールを自動で全部使う。プルダウンにも shieldRule に合うルールだけを出す
      { key: 'shield', label: 'MEシールドプラス', short: 'シールド+', group: 'me', ruleIds: [], hint: /./, shieldOnly: true }
    ],
    // モービルアイのルールの見分け方（ルール名が「ME」で始まる、Mobileye を含む、または Shield+ のルール）
    meRule: /^\s*ME(?![a-z])|[Mm]obileye|モービルアイ|[Ss][Hh][Ii][Ee][Ll][Dd]|シールド|(?:PCW|PDZ)[\s_-]*[LR]_?(?:REAR|FRONT)|[LR]_(?:REAR|FRONT)/,
    // Shield+ のルール（「MEシールドプラス」の項目だけで数え、ほかのモービルアイの項目では数えない。
    //   例：「PCW L_REAR BACK」を名前の PCW で ME歩行者警報 にも数えないように）
    shieldRule: /shield|シールド|(?:PCW|PDZ)[\s_-]*[LR]_?(?:REAR|FRONT)|[LR]_(?:REAR|FRONT)/i,
    comments: {
      brake: {
        up:   '急ブレーキが普段より増えています。車間距離と早めの減速を意識しましょう。',
        down: '急ブレーキが普段より減っています。この調子で続けましょう。'
      },
      accel: {
        up:   '急加速が普段より増えています。発進はゆっくり、穏やかなアクセル操作を。',
        down: '急加速が普段より減っています。穏やかな発進ができています。'
      },
      speed: {
        up:   '速度超過が普段より増えています。時間に余裕を持ち、制限速度を守りましょう。',
        down: '速度管理が改善しています。今週も継続しましょう。'
      },
      corner: {
        up:   '急旋回が普段より増えています。カーブや交差点の手前で十分に減速しましょう。',
        down: '急旋回が普段より減っています。この調子で続けましょう。'
      },
      stop: {
        up:   '一時停止の未実施が普段より増えています。停止線で完全に止まり、左右の安全を確認しましょう。',
        down: '一時停止の守り方が改善しています。引き続き確実に止まりましょう。'
      },
      tailgate: {
        up:   '車間距離不足が普段より増えています。前の車との車間を十分にとりましょう。',
        down: '車間の取り方が改善しています。今週も継続しましょう。'
      },
      belt: {
        up:   'シートベルト未着用が普段より増えています。発進前に必ずシートベルトを着用しましょう。',
        down: 'シートベルト未着用が普段より減っています。引き続き必ず着用しましょう。'
      },
      phone: {
        up:   '運転中のスマホ使用が普段より増えています。運転中はスマホを操作・通話しないよう徹底しましょう。',
        down: 'スマホの警報が普段より減っています。引き続き運転中は使わないようにしましょう。'
      },
      smoke: {
        up:   '運転中の喫煙が普段より増えています。喫煙は休憩中に、停車してからにしましょう。',
        down: '喫煙の警報が普段より減っています。この調子で続けましょう。'
      },
      idle: {
        up:   'アイドリングが普段より増えています。停車中はエンジンを止め、燃料の無駄を減らしましょう。',
        down: 'アイドリングが普段より減っています。この調子で続けましょう。'
      },
      fcw: {
        up:   '追突警報が普段より増えています。前の車との距離を保ち、早めのブレーキを心がけましょう。',
        down: '追突警報が普段より減っています。この調子で続けましょう。'
      },
      hmw: {
        up:   '車間警報が普段より増えています。前の車との車間を十分にとりましょう。',
        down: '車間の取り方が改善しています。今週も継続しましょう。'
      },
      ldw: {
        up:   '車線逸脱警報が普段より増えています。疲れや脇見がないか確認し、車線の中央を保ちましょう。',
        down: '車線逸脱警報が普段より減っています。この調子で続けましょう。'
      },
      pcw: {
        up:   '歩行者警報が普段より増えています。交差点や生活道路では歩行者・自転車に特に注意しましょう。',
        down: '歩行者警報が普段より減っています。引き続き周囲に注意しましょう。'
      },
      shield: {
        up:   'シールドプラス（死角の歩行者・自転車）の警報が普段より増えています。右左折や発進の前に、ミラーと目視で車両の周りを確認しましょう。',
        down: 'シールドプラスの警報が普段より減っています。引き続き死角の確認を続けましょう。'
      }
    },
    // 連続運転時間（改善基準告示）：連続運転は4時間まで。4時間ごとに合計30分以上の休憩（1回おおむね10分以上なら分割可）
    drive: {
      limitMin: 240,          // 連続運転の上限（分）
      breakTotalMin: 30,      // 必要な休憩の合計（分）
      breakUnitMin: 10        // 休憩として数える1回の最低時間（分）。これ未満の停車は運転の続きとみなす
    },
    // 「判定に使うルール」の「連続運転時間」で選べる基準（先頭が既定。選んだものはブラウザに保存）
    drivePresets: [
      { limitMin: 240, breakTotalMin: 30, breakUnitMin: 10, note: '改善基準告示' },
      { limitMin: 180, breakTotalMin: 20, breakUnitMin: 10 },
      { limitMin: 120, breakTotalMin: 15, breakUnitMin: 10 },
      { limitMin: 120, breakTotalMin: 10, breakUnitMin: 10 }
    ],
    // {h}：連続運転の上限（例：4時間）、{brk}：休憩の合計（分）、{unit}：1回の休憩の最低（分）
    driveComment: '連続運転が{h}を超えていました（最長{max}）。{h}ごとに合計{brk}分以上（1回{unit}分以上）の休憩をとりましょう。',
    goodComment:    '前日は注意が必要な運転の記録がありませんでした。引き続き安全運転を。',
    steadyComment:  '普段と大きな変化はありません。引き続き安全運転を。',
    noBaseComment:  '比較できる過去データがありません。今日から傾向を確認していきます。',
    lowDataComment: '（前日の走行距離が短いため、比較は参考程度です）'
  };

  var STATUS = {
    warn:   { label: '注意',     order: 0 },
    better: { label: '改善',     order: 1 },
    good:   { label: '良好',     order: 2 },
    flat:   { label: '変化なし', order: 3 },
    nobase: { label: '比較なし', order: 4 },
    low:    { label: '参考',     order: 5 }
  };

  var UNKNOWN_DRIVER = { UnknownDriverId: 1, NoDriverId: 1 };

  // ===== ユーティリティ ===================================================
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function ymd(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function md(d) { return (d.getMonth() + 1) + '/' + d.getDate(); }
  function parseYmd(s) { var p = s.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
  function addDays(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
  function idOf(x) { return !x ? null : (typeof x === 'string' ? x : x.id); }
  function fmt1(n) { return n == null ? '–' : (Math.round(n * 10) / 10).toFixed(1); }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function $(id) { return document.getElementById(id); }

  var store = {
    get: function (k) { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } },
    set: function (k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* 保存不可でも動作は継続 */ } }
  };

  // ===== データ取得 =======================================================
  function multiCall(api, calls) {
    return new Promise(function (resolve, reject) { api.multiCall(calls, resolve, reject); });
  }

  // 画面のグループ選択を優先。未選択なら MyGeotab 上部のグループフィルターに従う
  function loadRaw(api, state, target, groupId, catsIn) {
    var dayStart = target;
    var dayEnd = addDays(target, 1);
    var baseStart = addDays(target, -CONFIG.baselineDays);
    var groups = groupId ? [{ id: groupId }]
      : (state && typeof state.getGroupFilter === 'function' ? state.getGroupFilter() : null);
    var groupFiltered = !!(groups && groups.length);
    // 注意：Trip / ExceptionEvent の検索は deviceSearch のグループ指定が効かない（車両IDのみ有効）。
    // そのためグループは Device の検索だけに使い、トリップとイベントは集計時に車両で絞り込む
    var deviceSearch = groupFiltered ? { groups: groups } : undefined;
    var range = { fromDate: baseStart.toISOString(), toDate: dayEnd.toISOString() };

    var cats = catsIn || activeCategories(groupId);
    var ruleIds = [];
    cats.forEach(function (c) {
      c.ruleIds.forEach(function (id) { if (ruleIds.indexOf(id) < 0) ruleIds.push(id); });
    });

    var calls = [
      ['Get', { typeName: 'Trip', search: { fromDate: range.fromDate, toDate: range.toDate } }],
      ['Get', { typeName: 'Device', search: deviceSearch || {} }],
      ['Get', { typeName: 'User', search: { isDriver: true } }],
      ['Get', { typeName: 'Rule' }]
    ];
    ruleIds.forEach(function (id) {
      calls.push(['Get', { typeName: 'ExceptionEvent', search: {
        fromDate: range.fromDate, toDate: range.toDate, ruleSearch: { id: id }
      } }]);
    });

    return multiCall(api, calls).then(function (res) {
      var byRule = {};
      ruleIds.forEach(function (id, i) { byRule[id] = res[4 + i] || []; });
      var raw = {
        trips: res[0] || [], devices: res[1] || [], users: res[2] || [], rules: res[3] || [],
        categories: cats, exceptionsByRule: byRule, dayStart: dayStart, dayEnd: dayEnd, baseStart: baseStart,
        groupFiltered: groupFiltered, scoreRules: scoreRulesOf(res[3] || []), scoreEvents: {}, fuelAt: null
      };
      // 2回目の取得：安全スコア用の警報と、燃費用の燃料の累計（どちらも失敗しても一覧は表示する）
      return Promise.all([loadScoreEvents(api, raw, range), loadFuel(api, raw)]).then(function () { return raw; });
    });
  }

  // 安全スコアに入れるルール（重大な警報と速度超過）：[{id, w, label, cap}]
  function scoreRulesOf(rules) {
    var S = CONFIG.score;
    var speed = S.types.filter(function (x) { return x.score; })[0];
    return rules.map(function (r) {
      if (r.id === S.speedRuleId) return { id: r.id, w: speed.w, label: speed.label };
      if (S.knownRules[r.id] || CONFIG.meRule.test(r.name || '')) return null;
      var t = S.types.filter(function (x) { return x.re.test(r.name || ''); })[0];
      return t && (t.sev === 'crit' || t.score) ? { id: r.id, w: t.w, label: t.label, cap: t.cap || 0, minSec: t.minSec || 0 } : null;
    }).filter(Boolean);
  }
  // 警報が続いた秒数（activeFrom〜activeTo、なければ duration "hh:mm:ss.fff"）。分からない・0秒のときは null
  function evSec(ev) {
    var s = (ev.activeTo ? +new Date(ev.activeTo) : NaN) - +new Date(ev.activeFrom);
    s = s / 1000;
    if (!(isFinite(s) && s > 0 && s < 86400) && typeof ev.duration === 'string') {
      var m = /^(?:(\d+)\.)?(\d+):(\d+):(\d+(?:\.\d+)?)$/.exec(ev.duration);
      if (m) s = (+(m[1] || 0)) * 86400 + (+m[2]) * 3600 + (+m[3]) * 60 + parseFloat(m[4]);
    }
    return isFinite(s) && s > 0 && s < 86400 ? s : null;
  }
  // minSec のある種類（脇見）は、続いた時間が minSec 秒未満なら数えない（ミラー・左右の安全確認などの短い視線を除くため）。
  // 続いた時間が分からない警報は数える
  function tooShort(r, ev) {
    if (!r.minSec) return false;
    var s = evSec(ev);
    return s != null && s < r.minSec;
  }
  // 1日あたりの上限（脇見の10回など）を数える。take(key, cap) が false なら上限を超えた分（点数に入れない）
  function makeCapper() {
    var used = {};
    return function (key, cap) {
      if (!cap) return true;
      used[key] = (used[key] || 0) + 1;
      return used[key] <= cap;
    };
  }
  function loadScoreEvents(api, raw, range) {
    if (!raw.scoreRules.length) return Promise.resolve();
    var calls = raw.scoreRules.map(function (r) {
      return ['Get', { typeName: 'ExceptionEvent', search: { fromDate: range.fromDate, toDate: range.toDate, ruleSearch: { id: r.id } } }];
    });
    return multiCall(api, calls).then(function (res) {
      raw.scoreRules.forEach(function (r, i) { raw.scoreEvents[r.id] = res[i] || []; });
    }, function () { raw.scoreRules = []; });
  }
  // 燃料の累計を、8日間の各日の0時（＋最終日の翌0時）の時点で取る（fromDate と toDate を同じにすると、その時点の値が返る）
  function loadFuel(api, raw) {
    var allowed = null;
    if (raw.groupFiltered) { allowed = {}; raw.devices.forEach(function (d) { allowed[d.id] = 1; }); }
    var devs = {};
    raw.trips.forEach(function (t) { var id = idOf(t.device); if (id && (!allowed || allowed[id])) devs[id] = 1; });
    var ids = Object.keys(devs), nB = CONFIG.baselineDays + 2;
    if (!ids.length) { raw.fuelAt = {}; return Promise.resolve(); }
    var calls = [];
    ids.forEach(function (id) {
      for (var i = 0; i < nB; i++) {
        var at = addDays(raw.baseStart, i).toISOString();
        calls.push(['Get', { typeName: 'StatusData', search: { deviceSearch: { id: id }, diagnosticSearch: { id: CONFIG.fuel.diagId }, fromDate: at, toDate: at } }]);
      }
    });
    var parts = [];
    for (var k = 0; k < calls.length; k += CONFIG.fuel.chunk) parts.push(calls.slice(k, k + CONFIG.fuel.chunk));
    return Promise.all(parts.map(function (p) { return multiCall(api, p); })).then(function (rs) {
      var flat = [].concat.apply([], rs), out = {};
      ids.forEach(function (id, di) {
        out[id] = [];
        for (var i = 0; i < nB; i++) {
          var list = flat[di * nB + i] || [], last = list[list.length - 1];
          out[id].push(last && typeof last.data === 'number' ? last.data : null);
        }
      });
      raw.fuelAt = out;
    }, function () { raw.fuelAt = null; });
  }

  // ===== 月次レポート：データ取得 =========================================
  // 呼び出しが多い時は分けて送る（1回の multiCall に入れすぎない）
  function multiChunk(api, calls, size) {
    size = size || CONFIG.fuel.chunk;
    var parts = [];
    for (var k = 0; k < calls.length; k += size) parts.push(calls.slice(k, k + size));
    if (!parts.length) return Promise.resolve([]);
    return Promise.all(parts.map(function (p) { return multiCall(api, p); })).then(function (rs) { return [].concat.apply([], rs); });
  }

  // 期間（from〜toExcl の前日まで）と、比較する前の期間（prevFrom〜from）のデータを取る。
  // 期間が長いので、トリップと警報は車両ごとに取る（全車両を一度に取ると件数の上限にかかるため）
  function loadMonthly(api, state, p, onStep) {
    var groups = p.groupId ? [{ id: p.groupId }]
      : (state && typeof state.getGroupFilter === 'function' ? state.getGroupFilter() : null);
    var groupFiltered = !!(groups && groups.length);
    var fromIso = p.prevFrom.toISOString(), toIso = p.toExcl.toISOString();
    onStep('車両とルールを取得しています…');
    return multiCall(api, [
      ['Get', { typeName: 'Device', search: groupFiltered ? { groups: groups } : {} }],
      ['Get', { typeName: 'User', search: { isDriver: true } }],
      ['Get', { typeName: 'Rule' }]
    ]).then(function (res) {
      var raw = { devices: res[0] || [], users: res[1] || [], rules: res[2] || [], cats: p.cats, trips: [], exByRule: {}, status: {} };
      raw.scoreRules = scoreRulesOf(raw.rules);
      var ruleIds = [];
      p.cats.forEach(function (c) { c.ruleIds.forEach(function (id) { if (ruleIds.indexOf(id) < 0) ruleIds.push(id); }); });
      raw.scoreRules.forEach(function (r) { if (ruleIds.indexOf(r.id) < 0) ruleIds.push(r.id); });
      var ids = raw.devices.map(function (d) { return d.id; });
      if (!ids.length) return raw;

      onStep('走行と警報のデータを取得しています（' + ids.length + '台）…');
      var calls = [], map = [];
      ids.forEach(function (id) {
        calls.push(['Get', { typeName: 'Trip', search: { deviceSearch: { id: id }, fromDate: fromIso, toDate: toIso } }]);
        map.push(null);
      });
      ids.forEach(function (id) {
        ruleIds.forEach(function (rid) {
          calls.push(['Get', { typeName: 'ExceptionEvent', search: { deviceSearch: { id: id }, ruleSearch: { id: rid }, fromDate: fromIso, toDate: toIso } }]);
          map.push(rid);
        });
      });
      return multiChunk(api, calls).then(function (rs) {
        rs.forEach(function (list, i) {
          if (map[i] === null) raw.trips = raw.trips.concat(list || []);
          else raw.exByRule[map[i]] = (raw.exByRule[map[i]] || []).concat(list || []);
        });
        onStep('オドメーターと燃料のデータを取得しています…');
        // ODO と燃料の累計を、期間の初め（from の0時）と終わり（toExcl の0時）で取る。取れなくてもレポートは作る
        var M = CONFIG.monthly, diags = M.odometerIds.concat([CONFIG.fuel.diagId]);
        // 前の期間の初め（prevFrom の0時）も取る：燃費の前月比（運転手教育用レポート）に使う
        var at = [fromIso, p.from.toISOString(), toIso], sc = [];
        ids.forEach(function (id) {
          diags.forEach(function (dg) {
            at.forEach(function (t) {
              sc.push(['Get', { typeName: 'StatusData', search: { deviceSearch: { id: id }, diagnosticSearch: { id: dg }, fromDate: t, toDate: t } }]);
            });
          });
        });
        var valOf = function (list) { var last = (list || [])[(list || []).length - 1]; return last && typeof last.data === 'number' ? last.data : null; };
        return multiChunk(api, sc).then(function (out) {
          var nAt = at.length, per = diags.length * nAt;
          ids.forEach(function (id, di) {
            var s = { odoStart: null, odoEnd: null, fuelPrev: null, fuelStart: null, fuelEnd: null };
            M.odometerIds.forEach(function (dg, k) {
              var a = valOf(out[di * per + k * nAt + 1]), b = valOf(out[di * per + k * nAt + 2]);
              if (s.odoStart == null && a != null) s.odoStart = a / 1000;
              if (s.odoEnd == null && b != null) s.odoEnd = b / 1000;
            });
            var f = M.odometerIds.length * nAt;
            s.fuelPrev = valOf(out[di * per + f]); s.fuelStart = valOf(out[di * per + f + 1]); s.fuelEnd = valOf(out[di * per + f + 2]);
            raw.status[id] = s;
          });
          return raw;
        }, function () { return raw; });
      });
    });
  }

  // ===== 月次レポート：集計 ===============================================
  function aggregateMonthly(raw, unit, p) {
    var devName = {}, userName = {};
    raw.devices.forEach(function (d) { devName[d.id] = d.name || d.id; });
    raw.users.forEach(function (u) { userName[u.id] = displayName(u); });
    var tFrom = p.from.getTime(), tTo = p.toExcl.getTime(), tPrev = p.prevFrom.getTime();
    var nDays = Math.round((tTo - tFrom) / 86400000);
    var zeros = function () { var a = []; for (var i = 0; i < nDays; i++) a.push(0); return a; };
    var lists = function () { var a = []; for (var i = 0; i < nDays; i++) a.push([]); return a; };
    var allowed = {};
    raw.devices.forEach(function (d) { allowed[d.id] = 1; });
    var slot = function (time) {
      var t = new Date(time).getTime();
      if (isNaN(t) || t < tPrev || t >= tTo) return null;
      return t >= tFrom ? 'cur' : 'prev';
    };
    var dayIdx = function (time) { return Math.max(0, Math.min(nDays - 1, Math.floor((new Date(time).getTime() - tFrom) / 86400000))); };
    var catsUsed = raw.cats.filter(function (c) { return c.ruleIds.length; });
    var newCounts = function (withDays) {
      var c = {};
      // sec：警報が続いた時間の合計（秒。速度超過・アイドリングの時間に使う）、secN：時間が分かった件数
      catsUsed.forEach(function (cat) { c[cat.key] = { cur: 0, prev: 0, byDay: withDays ? zeros() : null, sec: { cur: 0, prev: 0 }, secN: { cur: 0, prev: 0 } }; });
      return c;
    };
    var fleet = { km: 0, prevKm: 0, kmByDay: zeros(), c: newCounts(true), pts: { cur: 0, prev: 0, byDay: zeros() } };
    var ents = {}, unknownKm = 0, tripsByDev = {};
    var devKmAll = {};   // 車両ごとの走行距離（燃料をドライバーに割り振るため）{cur, prev}
    var keyOf = function (devId, drvId) { return unit === 'device' ? devId : (drvId && !UNKNOWN_DRIVER[drvId] ? drvId : null); };
    var ent = function (key) {
      if (!ents[key]) {
        ents[key] = { id: key, name: unit === 'driver' ? (userName[key] || key) : (devName[key] || key),
          km: 0, prevKm: 0, kmByDay: zeros(), tripsByDay: lists(), c: newCounts(true),
          pts: { cur: 0, prev: 0, byDay: zeros() }, crit: {}, critByDay: lists().map(function () { return {}; }), devs: {}, drvs: {},
          driveMin: { cur: 0, prev: 0 }, devKm: {}, prevTripsByDay: {} };
      }
      return ents[key];
    };

    raw.trips.forEach(function (tr) {
      var devId = idOf(tr.device), drvId = idOf(tr.driver);
      if (!allowed[devId]) return;
      var known = drvId && !UNKNOWN_DRIVER[drvId];
      var ts = new Date(tr.start).getTime();
      var te = tr.stop ? new Date(tr.stop).getTime() : (spanMin(tr.drivingDuration) != null ? ts + spanMin(tr.drivingDuration) * 60000 : ts);
      if (known) (tripsByDev[devId] = tripsByDev[devId] || []).push({ s: ts, e: te, drv: drvId });
      var s = slot(tr.start);
      if (!s) return;
      var km = tr.distance || 0;
      if (s === 'cur') { fleet.km += km; fleet.kmByDay[dayIdx(tr.start)] += km; } else fleet.prevKm += km;
      (devKmAll[devId] = devKmAll[devId] || { cur: 0, prev: 0 })[s] += km;
      var key = keyOf(devId, drvId);
      if (!key) { if (s === 'cur') unknownKm += km; return; }
      var e = ent(key);
      (e.devKm[devId] = e.devKm[devId] || { cur: 0, prev: 0 })[s] += km;
      e.driveMin[s] += Math.max(0, (te - ts) / 60000);
      if (s === 'prev') {
        e.prevKm += km;
        var pdi = Math.floor((ts - tPrev) / 86400000);
        (e.prevTripsByDay[pdi] = e.prevTripsByDay[pdi] || []).push({ s: ts, e: te });
        return;
      }
      var di = dayIdx(tr.start);
      e.km += km; e.kmByDay[di] += km;
      e.tripsByDay[di].push({ s: ts, e: te });
      e.devs[devId] = 1; if (known) e.drvs[drvId] = 1;
    });

    var driverFromTrip = function (devId, time) {
      var t = new Date(time).getTime(), list = tripsByDev[devId] || [];
      for (var i = 0; i < list.length; i++) { if (t >= list[i].s && t <= list[i].e) return list[i].drv; }
      return null;
    };
    // 警報を車両・ドライバーに割り当てる（fn(s, key, di)：key が null でも全体の集計には入れる）
    var eachEvent = function (rid, fn) {
      (raw.exByRule[rid] || []).forEach(function (ev) {
        var s = slot(ev.activeFrom), devId = idOf(ev.device);
        if (!s || !allowed[devId]) return;
        var drvId = idOf(ev.driver);
        if (unit === 'driver' && (!drvId || UNKNOWN_DRIVER[drvId])) drvId = driverFromTrip(devId, ev.activeFrom);
        // abs：前の期間の初日から数えた日（脇見の1日あたりの上限を、前の期間も含めて日ごとに数えるため）
        fn(s, keyOf(devId, drvId), dayIdx(ev.activeFrom), devId, Math.floor((new Date(ev.activeFrom).getTime() - tPrev) / 86400000), ev);
      });
    };
    var takeFleet = makeCapper(), takeEnt = makeCapper();
    catsUsed.forEach(function (cat) {
      cat.ruleIds.forEach(function (rid) {
        eachEvent(rid, function (s, key, di, devId, abs, ev) {
          fleet.c[cat.key][s]++;
          if (s === 'cur') fleet.c[cat.key].byDay[di]++;
          if (key) {
            var ec = ent(key).c[cat.key], sec = evSec(ev);
            ec[s]++; if (s === 'cur') ec.byDay[di]++;
            if (sec != null) { ec.sec[s] += sec; ec.secN[s]++; }
          }
        });
      });
    });
    raw.scoreRules.forEach(function (r) {
      eachEvent(r.id, function (s, key, di, devId, abs, ev) {
        if (tooShort(r, ev)) return;   // 2秒未満の脇見は数えない
        // 全体：車両ごと・1日ごとに上限を数える
        if (takeFleet(devId + '|' + abs + '|' + r.label, r.cap)) {
          fleet.pts[s] += r.w;
          if (s === 'cur') fleet.pts.byDay[di] += r.w;
        }
        if (!key) return;
        var e = ent(key);
        if (s === 'cur') {   // 回数の表示は上限に関係なく実際の回数
          e.crit[r.label] = (e.crit[r.label] || 0) + 1;
          e.critByDay[di][r.label] = (e.critByDay[di][r.label] || 0) + 1;   // 日ごとの内訳（スコアが下がった原因）
        }
        if (!takeEnt(key + '|' + abs + '|' + r.label, r.cap)) return;
        e.pts[s] += r.w;
        if (s === 'cur') e.pts.byDay[di] += r.w;
      });
    });

    // 輸送回数（拠点に戻った回数）。拠点は前の期間も含めた走行から車両ごとに見つける
    var rr = tripRuns(raw.trips, function (d) { return !!allowed[d]; }, tFrom, raw.centerOf);
    fleet.runsByDay = zeros();
    rr.runs.forEach(function (r) {
      if (r.di < 0 || r.di >= nDays) return;
      fleet.runsByDay[r.di]++;
      var key = keyOf(r.devId, r.drv);
      if (!key || !ents[key]) return;
      (ents[key].runsByDay = ents[key].runsByDay || zeros())[r.di]++;
    });

    var hasScore = raw.scoreRules.length > 0;
    var fuelKm = 0, fuelL = 0;
    var rows = Object.keys(ents).map(function (k) { return ents[k]; }).filter(function (e) { return e.km > 0; }).map(function (e) {
      e.activeDays = e.kmByDay.filter(function (km) { return km > 0; }).length;
      // 輸送回数：合計、2回以上の日、1回の日（乗った車両の拠点が分からない時は null）
      e.hasRuns = Object.keys(e.devs).some(function (d) { return rr.bases[d]; });
      e.runsByDay = e.hasRuns ? (e.runsByDay || zeros()) : null;
      if (e.hasRuns) {
        e.runs = e.runsByDay.reduce(function (a, n) { return a + n; }, 0);
        e.runDays2 = e.runsByDay.filter(function (n) { return n >= 2; }).length;
        e.runDays1 = e.runsByDay.filter(function (n) { return n === 1; }).length;
      }
      e.driveOverDays = 0; e.maxCont = 0;
      e.driveByDay = e.tripsByDay.map(function (list) {   // 日ごとの最長の連続運転と休憩不足（個人のレポート用）
        var d = continuousDrive(list);
        if (!d) return null;
        if (d.exceeded) e.driveOverDays++;
        if (d.maxMin > e.maxCont) e.maxCont = d.maxMin;
        return d;
      });
      e.score = hasScore ? scoreOf(e.pts.cur, e.km) : null;
      e.prevScore = hasScore && e.prevKm > 0 ? scoreOf(e.pts.prev, e.prevKm) : null;
      e.lowDays = hasScore ? e.kmByDay.filter(function (km, i) { return km > 0 && scoreOf(e.pts.byDay[i], km) < CONFIG.score.okScore; }).length : null;
      // 前の期間の休憩不足の日数（運転手教育用レポートの前月比）
      e.prevDriveOverDays = Object.keys(e.prevTripsByDay).filter(function (k) { var d = continuousDrive(e.prevTripsByDay[k]); return d && d.exceeded; }).length;
      // 燃費：車両の燃料の使用量を、その車両で走った距離の割合でドライバーに割り振る（車両単位なら車両の燃費そのもの）
      var fuelFor = function (s) {
        var L = 0, kmF = 0;
        Object.keys(e.devKm).forEach(function (d) {
          var st = raw.status[d] || {}, mine = e.devKm[d][s], all = (devKmAll[d] || {})[s];
          var a = s === 'cur' ? st.fuelStart : st.fuelPrev, b = s === 'cur' ? st.fuelEnd : st.fuelStart;
          var used = a != null && b != null ? b - a : null;
          if (!(mine > 0 && all > 0 && used > 0) || all / used > CONFIG.fuel.maxKmPerL) return;
          L += used * mine / all; kmF += mine;
        });
        var kpl = L > 0 ? kmF / L : null;
        return kpl != null && kpl <= CONFIG.fuel.maxKmPerL ? { kpl: kpl, km: kmF, L: L } : null;
      };
      var fc = fuelFor('cur'), fp = fuelFor('prev');
      e.kpl = fc ? fc.kpl : null;
      e.prevKpl = fp ? fp.kpl : null;
      if (unit === 'device') {
        var st = raw.status[e.id] || {};
        e.odoStart = st.odoStart; e.odoEnd = st.odoEnd;
        if (fc) { fuelKm += fc.km; fuelL += fc.L; }
      }
      return e;
    }).sort(function (a, b) {
      var sa = a.score == null ? 101 : a.score, sb = b.score == null ? 101 : b.score;
      return sa - sb || b.driveOverDays - a.driveOverDays || String(a.name).localeCompare(String(b.name), 'ja');
    });

    fleet.score = hasScore && fleet.km > 0 ? scoreOf(fleet.pts.cur, fleet.km) : null;
    fleet.prevScore = hasScore && fleet.prevKm > 0 ? scoreOf(fleet.pts.prev, fleet.prevKm) : null;
    fleet.scoreByDay = fleet.kmByDay.map(function (km, i) { return hasScore && km > 0 ? scoreOf(fleet.pts.byDay[i], km) : null; });
    fleet.driveOverDays = rows.reduce(function (a, r) { return a + r.driveOverDays; }, 0);
    fleet.kpl = fuelL > 0 ? fuelKm / fuelL : null;
    var runRows = rows.filter(function (r) { return r.hasRuns; });
    fleet.hasRuns = runRows.length > 0;
    fleet.runs = runRows.reduce(function (a, r) { return a + r.runs; }, 0);
    fleet.runDays2 = runRows.reduce(function (a, r) { return a + r.runDays2; }, 0);
    fleet.runDays1 = runRows.reduce(function (a, r) { return a + r.runDays1; }, 0);
    return { rows: rows, fleet: fleet, cats: catsUsed, nDays: nDays, hasScore: hasScore, unknownKm: unknownKm, unit: unit,
      from: p.from, toExcl: p.toExcl, prevFrom: p.prevFrom, devName: devName, userName: userName,
      users: raw.users, devices: raw.devices };
  }

  // 安全スコア（ヒートマップダッシュボードと同じ式）
  function scoreOf(pts, km) {
    var r = pts / Math.max(km, CONFIG.score.minKm) * 100;
    return Math.round(100 * Math.exp(-r / 20));
  }
  function scoreCls(s) { var S = CONFIG.score; return s == null ? '' : s >= S.okScore ? 's-good' : s >= S.lowScore ? 's-mid' : 's-bad'; }

  // 画面で選んだルール（このブラウザに保存）があれば CONFIG より優先する
  // 選択はグループごとに保存（例：三井物産のグループでだけ専用ルールを使う）
  var RULE_STORE_KEY = 'tenkoReport:rules';
  function ruleStoreKey(groupId) { return RULE_STORE_KEY + ':' + (groupId || 'all'); }
  function activeCategories(groupId) {
    var ov = store.get(ruleStoreKey(groupId)) || {};
    return CONFIG.categories.map(function (c) {
      return { key: c.key, label: c.label, group: c.group, ruleIds: ov[c.key] ? [ov[c.key]] : c.ruleIds.slice(), overridden: !!ov[c.key] };
    });
  }

  // ドライバーの表示名。
  // 漢字・かなの名前は MyGeotab 上で「名」欄に姓、「姓」欄に名が入っていることが多いため、
  // MyGeotab の画面と同じ「firstName lastName」の順（例：沢津橋 貴之）で表示する。
  // ローマ字の名前は「lastName firstName」（例：Maekawa Tomoya）のまま。
  var CJK = /[぀-ヿ㐀-鿿豈-﫿]/;
  function displayName(u) {
    var first = (u.firstName || '').trim(), last = (u.lastName || '').trim();
    var parts = CJK.test(first + last) ? [first, last] : [last, first];
    return parts.filter(Boolean).join(' ') || u.name || u.id;
  }

  // ===== 連続運転時間 =====================================================
  // Trip の時間の長さ（"hh:mm:ss" または "d.hh:mm:ss"）を分に
  function spanMin(s) {
    if (!s || typeof s !== 'string') return null;
    var m = /^(?:(\d+)\.)?(\d+):(\d+):(\d+(?:\.\d+)?)$/.exec(s);
    return m ? (+(m[1] || 0)) * 1440 + (+m[2]) * 60 + (+m[3]) + (+m[4]) / 60 : null;
  }
  function fmtDur(min) {
    var m = Math.round(min), h = Math.floor(m / 60);
    return h ? h + '時間' + (m % 60 ? (m % 60) + '分' : '') : m + '分';
  }
  // 連続運転の基準：選んだもの（ブラウザに保存）を CONFIG.drive に入れる
  var DRIVE_STORE_KEY = 'tenkoReport:drivePreset';
  function setDrivePreset(i) {
    var P = CONFIG.drivePresets[i] || CONFIG.drivePresets[0];
    CONFIG.drive.limitMin = P.limitMin; CONFIG.drive.breakTotalMin = P.breakTotalMin; CONFIG.drive.breakUnitMin = P.breakUnitMin;
  }
  function drivePresetIndex() {
    var D = CONFIG.drive;
    for (var i = 0; i < CONFIG.drivePresets.length; i++) {
      var P = CONFIG.drivePresets[i];
      if (P.limitMin === D.limitMin && P.breakTotalMin === D.breakTotalMin && P.breakUnitMin === D.breakUnitMin) return i;
    }
    return -1;
  }
  (function () { var i = store.get(DRIVE_STORE_KEY); if (typeof i === 'number' && CONFIG.drivePresets[i]) setDrivePreset(i); })();
  // 文面の {h}{brk}{unit} を、いまの基準で置き換える
  function driveTxt(s) {
    var D = CONFIG.drive;
    return String(s || '').replace(/\{h\}/g, fmtDur(D.limitMin)).replace(/\{brk\}/g, D.breakTotalMin).replace(/\{unit\}/g, D.breakUnitMin);
  }
  function drivePresetLabel(P) {
    return fmtDur(P.limitMin) + 'ごとに休憩' + P.breakTotalMin + '分以上';   // note はプルダウンの幅に入らないので、選択肢の説明（title）に出す
  }
  // 前日の走行（list：{s: 開始時刻ms, e: 終了時刻ms}）から、最長の連続運転時間と休憩不足を求める
  //  ・走行と走行のあいだの停車が breakUnitMin 分以上なら休憩として合算し、合計が breakTotalMin 分になったらカウントを0に戻す
  //  ・連続運転が limitMin 分を超えたら「休憩不足」
  function continuousDrive(list) {
    var D = CONFIG.drive;
    var trips = list.filter(function (t) { return t.e > t.s; }).sort(function (a, b) { return a.s - b.s; });
    if (!trips.length) return null;
    var cont = 0, brk = 0, max = 0, exceedAt = null, driveTotal = 0;
    trips.forEach(function (t, i) {
      var dur = (t.e - t.s) / 60000;
      driveTotal += dur;
      if (exceedAt === null && cont + dur > D.limitMin) exceedAt = t.s + (D.limitMin - cont) * 60000;
      cont += dur;
      if (cont > max) max = cont;
      var next = trips[i + 1];
      if (!next) return;
      var gap = Math.max(0, (next.s - t.e) / 60000);
      if (gap >= D.breakUnitMin) {
        brk += gap;
        if (brk >= D.breakTotalMin) { cont = 0; brk = 0; }
      }
    });
    return { maxMin: max, exceeded: exceedAt !== null, exceedAt: exceedAt, driveMin: driveTotal };
  }

  // ===== 輸送回数 =========================================================
  function distM(a, b) {   // 2点間のおおよその距離（m）
    var k = Math.PI / 180, x = (b.lon - a.lon) * k * Math.cos((a.lat + b.lat) / 2 * k), y = (b.lat - a.lat) * k;
    return Math.sqrt(x * x + y * y) * 6371000;
  }
  // trips：Trip の一覧、allowed(devId)：対象の車両か、t0：日の数え始め（0時）
  // 戻り値 { bases: {車両ID: {lat, lon}}, runs: [{devId, drv, di, open}] }
  //  di：t0 から数えた日（0〜）、open：その日のうちに拠点に戻らずに終わった回
  //  centerOf(devId)：その車両の決めたセンター {lat, lon}（無い車両は null → 車両ごとに自動で見つけた場所）
  //  戻り値の detected：車両ごとに自動で見つけた「夜に止めている場所」（センターの確認画面用）
  function tripRuns(trips, allowed, t0, centerOf) {
    var C = CONFIG.runs, byDev = {}, out = { bases: {}, detected: {}, runs: [] };
    trips.forEach(function (tr) {
      var devId = idOf(tr.device);
      if (!devId || !allowed(devId)) return;
      var p = tr.stopPoint, s = new Date(tr.start).getTime();
      if (isNaN(s)) return;
      var e = tr.stop ? new Date(tr.stop).getTime() : s;
      (byDev[devId] = byDev[devId] || []).push({ s: s, e: isNaN(e) ? s : e, km: tr.distance || 0, drv: idOf(tr.driver),
        stop: p && isFinite(p.y) && isFinite(p.x) && (p.x || p.y) ? { lat: p.y, lon: p.x } : null });
    });
    var dayOf = function (t) { return Math.floor((t - t0) / 86400000); };
    Object.keys(byDev).forEach(function (devId) {
      var center = centerOf ? centerOf(devId) : null;
      var radius = center ? C.center.radiusM : C.baseRadiusM;
      var list = byDev[devId].sort(function (a, b) { return a.s - b.s; });
      // 拠点：毎日最後に止まった場所（夜に止めておく場所）で、一番多い網目
      var last = {};
      list.forEach(function (t) { if (t.stop) last[dayOf(t.s)] = t.stop; });
      var cells = {};
      Object.keys(last).forEach(function (d) {
        var p = last[d], key = Math.round(p.lat / C.gridDeg) + ',' + Math.round(p.lon / C.gridDeg);
        (cells[key] = cells[key] || []).push(p);
      });
      var best = null;
      Object.keys(cells).forEach(function (k) { if (!best || cells[k].length > best.length) best = cells[k]; });
      var nDaysSeen = Object.keys(last).length;
      if (best && best.length >= C.minNights) {
        out.detected[devId] = { lat: best.reduce(function (a, p) { return a + p.lat; }, 0) / best.length,
          lon: best.reduce(function (a, p) { return a + p.lon; }, 0) / best.length, nights: best.length, days: nDaysSeen };
      }
      var base;
      if (center) {   // 決めたセンター。夜にセンターに止めた日の数も数えておく
        base = { lat: center.lat, lon: center.lon, days: nDaysSeen, fixed: true,
          nights: Object.keys(last).filter(function (d) { return distM(last[d], center) <= radius; }).length };
      } else base = out.detected[devId];
      if (!base) return;
      out.bases[devId] = base;
      // 回数：拠点から出発し、minAwayKm 以上走って、拠点（radius 以内）に止まったら1回。
      // 拠点以外（自宅など）から出発して拠点に来た分は数えない
      // fromBase：今の外出が拠点から出発したものか。夜に拠点以外（自宅など）に止めている車両は、最初は拠点以外から出発
      var det = out.detected[devId];
      var fromBase = !center || !det || distM(det, center) <= radius;
      var away = 0, day = null, drv = null, lastAtBase = fromBase;
      var close = function () {
        if (day === null) return;
        // 日の終わりに、拠点に戻らないまま配送していた分も1回と数える
        if (fromBase && away >= C.minAwayKm) out.runs.push({ devId: devId, drv: drv, di: day, open: true });
        if (!lastAtBase) fromBase = false;   // 拠点以外で夜を越した → 次の日は拠点以外から出発（この分は数え済み）
        away = 0;
      };
      list.forEach(function (t) {
        var d = dayOf(t.s);
        if (d !== day) { close(); day = d; }
        away += t.km; drv = t.drv;
        var atBase = !!(t.stop && distM(t.stop, base) <= radius);
        if (atBase) {
          if (fromBase && away >= C.minAwayKm) out.runs.push({ devId: devId, drv: t.drv, di: d, open: false, at: t.e });   // at：拠点に着いた時刻
          away = 0; fromBase = true;   // 拠点に着いた：次の外出は拠点から
        }
        lastAtBase = atBase;
      });
      close();
    });
    return out;
  }

  // 決めたセンターの位置 {lat, lon, name, address}。住所から求めた位置はこのブラウザに保存して、次からは検索しない。
  // 位置が分からない時は null（→ 車両ごとに自動で見つけた拠点を使う）
  function getCenter(api) {
    var c = CONFIG.runs.center;
    if (!c || (!c.address && c.lat == null)) return Promise.resolve(null);
    if (c.lat != null && c.lon != null) return Promise.resolve({ lat: c.lat, lon: c.lon, name: c.name, address: c.address });
    // デモの時は別の保存先にする（デモの位置を本番で使わないように）
    var key = 'tenkoReport:centerLL:' + (isDemo ? 'demo:' : '') + c.address, saved = store.get(key);
    if (saved && isFinite(saved.lat) && isFinite(saved.lon)) return Promise.resolve({ lat: saved.lat, lon: saved.lon, name: c.name, address: c.address });
    return multiCall(api, [['GetCoordinates', { addresses: [c.address] }]]).then(function (res) {
      var p = res && res[0] && res[0][0];
      if (!p || !isFinite(p.y) || !isFinite(p.x) || (!p.x && !p.y)) return null;
      store.set(key, { lat: p.y, lon: p.x });
      return { lat: p.y, lon: p.x, name: c.name, address: c.address };
    }, function () { return null; });
  }

  // 車両ごとの拠点を、近いもの（baseRadiusM 以内）どうしでまとめる → センターの候補（車両の多い順）
  function groupBases(bases) {
    var R = CONFIG.runs.baseRadiusM, groups = [];
    Object.keys(bases).sort(function (a, b) { return bases[b].nights - bases[a].nights; }).forEach(function (devId) {
      var b = bases[devId];
      var g = groups.filter(function (x) { return distM(x, b) <= R; })[0];
      if (!g) { g = { lat: b.lat, lon: b.lon, devs: [] }; groups.push(g); }
      g.devs.push(devId);
      g.lat = (g.lat * (g.devs.length - 1) + b.lat) / g.devs.length;
      g.lon = (g.lon * (g.devs.length - 1) + b.lon) / g.devs.length;
    });
    return groups.sort(function (a, b) { return b.devs.length - a.devs.length; });
  }

  // ===== 集計・判定 =======================================================
  function aggregate(raw, unit) {
    var devName = {}, userName = {};
    raw.devices.forEach(function (d) { devName[d.id] = d.name; });
    raw.users.forEach(function (u) {
      userName[u.id] = displayName(u);
    });

    var ents = {};
    var unknownKm = 0;
    var t0 = raw.baseStart.getTime(), t1 = raw.dayStart.getTime(), t2 = raw.dayEnd.getTime();

    function keyOf(devId, drvId) {
      if (unit === 'device') return devId;
      return drvId && !UNKNOWN_DRIVER[drvId] ? drvId : null;
    }
    var nDays = CONFIG.baselineDays + 1;   // 比較の7日間＋前日（グラフ用の日別データ）
    var zeros = function () { var a = []; for (var i = 0; i < nDays; i++) a.push(0); return a; };
    function dayIndex(time) {
      var i = Math.floor((new Date(time).getTime() - t0) / 86400000);
      return Math.max(0, Math.min(nDays - 1, i));
    }
    function ent(key) {
      if (!ents[key]) {
        var c = {};
        CONFIG.categories.forEach(function (cat) { c[cat.key] = { day: 0, base: 0, byDay: zeros() }; });
        ents[key] = {
          id: key,
          name: unit === 'driver' ? (userName[key] || key) : (devName[key] || key),
          dayKm: 0, baseKm: 0, c: c, kmByDay: zeros(), dayTrips: [],   // dayTrips：前日の走行（連続運転時間の計算用）
          pts: { day: 0, base: 0, byDay: zeros(), dayTypes: {}, dayPts: {}, cnt: {} },   // cnt：種類別・日ごとの回数（スコア減点の警報の列用）。安全スコア用の重み付き点数（dayTypes：前日の種類別の回数）
          kmDevDay: {},                                // 車両ごと・日ごとの走行距離（燃費の計算用）
          devs: {}, drvs: {}   // 前日にこの対象と組んだ車両／ドライバー（絞り込み用）
        };
        ents[key][unit === 'driver' ? 'drvs' : 'devs'][key] = 1;
      }
      return ents[key];
    }
    function slot(time) {
      var t = new Date(time).getTime();
      if (isNaN(t) || t < t0 || t >= t2) return null;
      return t >= t1 ? 'day' : 'base';
    }

    var tripsByDev = {};
    var driversSeen = {};
    var devDayKm = {};
    // グループ指定時は、そのグループの車両（Device の検索結果）のデータだけを集計する
    var allowedDev = null;
    if (raw.groupFiltered) {
      allowedDev = {};
      raw.devices.forEach(function (d) { allowedDev[d.id] = 1; });
    }
    var inScope = function (devId) { return !allowedDev || !!allowedDev[devId]; };

    raw.trips.forEach(function (tr) {
      var devId = idOf(tr.device), drvId = idOf(tr.driver);
      if (!inScope(devId)) return;
      var known = drvId && !UNKNOWN_DRIVER[drvId];
      if (known) {
        (tripsByDev[devId] = tripsByDev[devId] || []).push({
          s: new Date(tr.start).getTime(), e: new Date(tr.stop || tr.start).getTime(), drv: drvId
        });
      }
      var s = slot(tr.start);
      if (!s) return;
      if (known) driversSeen[drvId] = 1;
      var key = keyOf(devId, drvId);
      var km = tr.distance || 0;
      var di = dayIndex(tr.start);
      (devDayKm[devId] = devDayKm[devId] || zeros())[di] += km;   // 車両の1日の走行（ドライバー不明も含む）
      if (!key) { if (s === 'day') unknownKm += km; return; }
      var e = ent(key);
      e[s + 'Km'] += km;
      e.kmByDay[di] += km;
      (e.kmDevDay[devId] = e.kmDevDay[devId] || zeros())[di] += km;
      if (s === 'day') {
        e.devs[devId] = 1; if (known) e.drvs[drvId] = 1;
        // 走行の開始・終了時刻（終了が無い時は drivingDuration から求める）
        var ts = new Date(tr.start).getTime();
        var te = tr.stop ? new Date(tr.stop).getTime() : (spanMin(tr.drivingDuration) != null ? ts + spanMin(tr.drivingDuration) * 60000 : ts);
        e.dayTrips.push({ s: ts, e: te });
      }
    });

    // 例外イベントにドライバーが付いていない時は、同じ車両・同じ時刻のトリップのドライバーで補う
    function driverFromTrip(devId, time) {
      var t = new Date(time).getTime();
      var list = tripsByDev[devId] || [];
      for (var i = 0; i < list.length; i++) { if (t >= list[i].s && t <= list[i].e) return list[i].drv; }
      return null;
    }

    var diag = raw.categories.map(function (cat) {
      var total = 0, assigned = 0, known = 0;
      cat.ruleIds.forEach(function (rid) {
        (raw.exceptionsByRule[rid] || []).forEach(function (ev) {
          var s = slot(ev.activeFrom);
          if (!s) return;
          var devId = idOf(ev.device), drvId = idOf(ev.driver);
          if (!inScope(devId)) return;
          total++;
          if (!drvId || UNKNOWN_DRIVER[drvId]) drvId = driverFromTrip(devId, ev.activeFrom);
          if (drvId) known++;   // 集計単位に関係なく、ドライバーが分かった件数
          var key = keyOf(devId, drvId);
          if (!key) return;
          assigned++;
          var cc = ent(key).c[cat.key];
          cc[s]++;
          cc.byDay[dayIndex(ev.activeFrom)]++;
        });
      });
      return { key: cat.key, label: cat.label, group: cat.group, auto: cat.auto, ruleIds: cat.ruleIds, overridden: cat.overridden,
        total: total, assigned: assigned, known: known };
    });

    // 安全スコア用の警報（重大な警報と速度超過）を、項目と同じやり方で車両・ドライバーに割り当てる
    // 脇見などの上限（cap）は、対象ごと・1日ごとに数える。回数の表示（dayTypes）は上限に関係なく実際の回数
    var take = makeCapper();
    raw.scoreRules.forEach(function (r) {
      (raw.scoreEvents[r.id] || []).forEach(function (ev) {
        var s = slot(ev.activeFrom);
        if (!s) return;
        if (tooShort(r, ev)) return;   // 2秒未満の脇見は数えない
        var devId = idOf(ev.device), drvId = idOf(ev.driver);
        if (!inScope(devId)) return;
        if (!drvId || UNKNOWN_DRIVER[drvId]) drvId = driverFromTrip(devId, ev.activeFrom);
        var key = keyOf(devId, drvId);
        if (!key) return;
        var p = ent(key).pts, di = dayIndex(ev.activeFrom);
        if (s === 'day') p.dayTypes[r.label] = (p.dayTypes[r.label] || 0) + 1;
        (p.cnt[r.label] = p.cnt[r.label] || zeros())[di]++;
        if (!take(key + '|' + di + '|' + r.label, r.cap)) return;
        if (s === 'day') p.dayPts[r.label] = (p.dayPts[r.label] || 0) + r.w;   // 前日の種類別の減点ポイント（内訳の表示用）
        p[s] += r.w;
        p.byDay[di] += r.w;
      });
    });

    // 車両の1日の燃料使用量（L）。累計の差。取れない日・おかしな値（減っている）は null
    function litres(devId, i) {
      var a = raw.fuelAt && raw.fuelAt[devId];
      if (!a || a[i] == null || a[i + 1] == null) return null;
      var d = a[i + 1] - a[i];
      return d >= 0 ? d : null;
    }
    // 燃費（km/L）：対象が乗った車両の燃料を、その日の走行距離の割合で分ける（車両別なら車両の燃料そのもの）
    function fuelOf(e) {
      if (!raw.fuelAt) return null;
      var kmD = zeros(), lD = zeros();
      Object.keys(e.kmDevDay).forEach(function (devId) {
        e.kmDevDay[devId].forEach(function (km, i) {
          var L = litres(devId, i), tot = (devDayKm[devId] || [])[i];
          if (L == null || !km || !tot) return;
          kmD[i] += km; lD[i] += L * km / tot;
        });
      });
      var kpl = function (km, l) { var v = l > 0 ? km / l : null; return v != null && v <= CONFIG.fuel.maxKmPerL ? v : null; };
      var sum = function (a, from, to) { var s = 0; for (var i = from; i < to; i++) s += a[i]; return s; };
      var n = nDays - 1;
      var byDay = kmD.map(function (km, i) { return kpl(km, lD[i]); });
      var res = { day: byDay[n], base: kpl(sum(kmD, 0, n), sum(lD, 0, n)), byDay: byDay };
      return res.day == null && res.base == null && byDay.every(function (v) { return v == null; }) ? null : res;
    }

    // 輸送回数（拠点に戻った回数）。拠点が見つからない車両は数えない（null）
    var rr = tripRuns(raw.trips, inScope, t0, raw.centerOf);
    var bases = rr.bases, detected = rr.detected, center = raw.centerOf ? raw.center : null;
    // runsByKey：輸送回数（戻らずに終わった回も含む）、backByKey：センター（拠点）に戻った回数、
    // backAt：前日にセンターに戻った時刻、openDay：前日、拠点に戻らないまま終わった配送があったか
    var runsByKey = {}, backByKey = {}, backAt = {}, openDay = {};
    rr.runs.forEach(function (r) {
      if (r.di < 0 || r.di >= nDays) return;
      var key = keyOf(r.devId, r.drv);
      if (!key) return;
      (runsByKey[key] = runsByKey[key] || zeros())[r.di]++;
      if (!r.open) (backByKey[key] = backByKey[key] || zeros())[r.di]++;
      if (r.di === nDays - 1) {
        if (r.open) openDay[key] = 1;
        else (backAt[key] = backAt[key] || []).push(r.at);
      }
    });

    var activeKeys = {};
    raw.categories.forEach(function (c) { activeKeys[c.key] = 1; });
    var hasScore = raw.scoreRules.length > 0;
    var rows = Object.keys(ents).map(function (k) { return ents[k]; })
      .filter(function (e) { return e.dayKm > 0; })   // 前日に運行した人（車両）が点呼対象
      .map(function (e) {
        e.drive = continuousDrive(e.dayTrips);
        e.score = hasScore ? {
          day: scoreOf(e.pts.day, e.dayKm),
          base: e.baseKm > 0 ? scoreOf(e.pts.base, e.baseKm) : null,
          byDay: e.kmByDay.map(function (km, i) { return km > 0 ? scoreOf(e.pts.byDay[i], km) : null; })
        } : null;
        e.fuel = fuelOf(e);
        e.sc = hasScore ? scoreColsOf(e) : null;   // スコア減点の警報（衝突警告・脇見など）の回数
        // 輸送回数：前日と、7日間の運行した日の平均。この対象が乗った車両の拠点が分からない時は null
        var hasBase = Object.keys(e.kmDevDay).some(function (d) { return rr.bases[d]; });
        if (hasBase) {
          var rb = runsByKey[e.id] || zeros(), nb = CONFIG.baselineDays, sumB = 0, daysB = 0;
          for (var i = 0; i < nb; i++) { if (e.kmByDay[i] > 0) { sumB += rb[i]; daysB++; } }
          var bb = backByKey[e.id] || zeros(), sumBk = 0;
          for (var j = 0; j < nb; j++) { if (e.kmByDay[j] > 0) sumBk += bb[j]; }
          var fixedC = Object.keys(e.kmDevDay).some(function (d) { return rr.bases[d] && rr.bases[d].fixed; });
          e.runs = { day: rb[nb], base: daysB ? sumB / daysB : null, byDay: rb,
            back: bb[nb], backBase: daysB ? sumBk / daysB : null, backByDay: bb,
            backAt: (backAt[e.id] || []).sort(function (a, b) { return a - b; }), open: !!openDay[e.id], fixed: fixedC };
        } else e.runs = null;
        return evaluate(e, activeKeys);
      })
      .sort(function (a, b) {
        return STATUS[a.status].order - STATUS[b.status].order || String(a.name).localeCompare(String(b.name), 'ja');
      });

    var byName = function (a, b) { return String(a.name).localeCompare(String(b.name), 'ja'); };
    return {
      rows: rows, unknownKm: unknownKm, diag: diag, rules: raw.rules, baseStart: raw.baseStart, dayStart: raw.dayStart,
      hasScore: hasScore, bases: bases, detected: detected, center: center, centerOf: raw.centerOf || null,
      vehicleOpts: raw.devices.map(function (d) { return { id: d.id, name: d.name || d.id }; }).sort(byName),
      driverOpts: Object.keys(driversSeen).map(function (id) { return { id: id, name: userName[id] || id }; }).sort(byName),
      users: raw.users.map(function (u) { return { id: u.id, name: userName[u.id] || u.id, activeTo: u.activeTo, companyGroups: u.companyGroups || [] }; })
    };
  }

  // 前日と過去7日間の回数から、増加（up）・減少（down）などを決める（項目の列と同じ基準）
  function trendOf(day, base, dayKm, baseKm) {
    var T = CONFIG.thresholds;
    var dayRate = dayKm > 0 ? day / dayKm * 100 : 0;
    var baseRate = baseKm > 0 ? base / baseKm * 100 : null;
    var trend = 'flat';
    if (baseRate === null) trend = 'nobase';
    else if (day >= T.minCount && (baseRate === 0 || dayRate >= baseRate * T.upRatio)) trend = 'up';
    else if (base >= T.minCount && baseRate * dayKm / 100 >= 1 && dayRate <= baseRate * T.downRatio) trend = 'down';
    return { dayRate: dayRate, baseRate: baseRate, trend: trend };
  }
  // スコア減点の警報（CONFIG.score.cols）の回数。表示だけに使う（判定・コメントには安全スコアとして反映済みなので二重に数えない）
  function scoreColsOf(e) {
    var nB = CONFIG.baselineDays;
    return CONFIG.score.cols.map(function (sc) {
      var byDay = e.pts.cnt[sc.label];
      if (!byDay) { byDay = []; for (var k = 0; k <= nB; k++) byDay.push(0); }
      var base = 0; for (var i = 0; i < nB; i++) base += byDay[i];
      var t = trendOf(byDay[nB], base, e.dayKm, e.baseKm);
      return { key: 'sc:' + sc.label, label: sc.label, short: sc.short || sc.label, group: 'sc',
        day: byDay[nB], base: base, dayRate: t.dayRate, baseRate: t.baseRate, trend: t.trend, byDay: byDay };
    });
  }

  // activeKeys：集計に使う項目（モービルアイを表示しない時は、その4項目を判定から外す）
  function evaluate(e, activeKeys) {
    var T = CONFIG.thresholds;
    e.cats = CONFIG.categories.filter(function (cat) { return !activeKeys || activeKeys[cat.key]; }).map(function (cat) {
      var c = e.c[cat.key];
      var dayRate = e.dayKm > 0 ? c.day / e.dayKm * 100 : 0;
      var baseRate = e.baseKm > 0 ? c.base / e.baseKm * 100 : null;
      var trend = 'flat';
      if (baseRate === null) trend = 'nobase';
      else if (c.day >= T.minCount && (baseRate === 0 || dayRate >= baseRate * T.upRatio)) trend = 'up';
      // 減少：普段なら前日の距離で1回以上は出ていたはず（期待値>=1）なのに、平均の半分以下だった
      else if (c.base >= T.minCount && baseRate * e.dayKm / 100 >= 1 && dayRate <= baseRate * T.downRatio) trend = 'down';
      return { key: cat.key, label: cat.label, short: cat.short || cat.label, group: cat.group,
        day: c.day, base: c.base, dayRate: dayRate, baseRate: baseRate, trend: trend, byDay: c.byDay };
    });

    var ups = e.cats.filter(function (c) { return c.trend === 'up'; });
    var downs = e.cats.filter(function (c) { return c.trend === 'down'; });
    var allZero = e.cats.every(function (c) { return c.day === 0; });
    var noBase = e.baseKm <= 0;
    e.lowData = e.dayKm < CONFIG.minDistanceKm;

    if (e.lowData) e.status = 'low';
    else if (ups.length) e.status = 'warn';
    else if (downs.length) e.status = 'better';
    else if (noBase) e.status = 'nobase';
    else if (allZero) e.status = 'good';
    else e.status = 'flat';

    e.changes = ups.concat(downs).map(function (c) {
      return { trend: c.trend, text: c.label + '：' + fmt1(c.baseRate) + ' → ' + fmt1(c.dayRate) + '回/100km' };
    });

    var lines = ups.map(function (c) { return CONFIG.comments[c.key].up; })
      .concat(downs.map(function (c) { return CONFIG.comments[c.key].down; }));

    // 安全スコア（前日）を判定とコメントに反映
    var S = CONFIG.score, sc = e.score, critDay = sc ? e.pts.day > 0 : false;
    if (sc && !e.lowData) {
      var detail = Object.keys(e.pts.dayTypes).sort(function (a, b) { return e.pts.dayTypes[b] - e.pts.dayTypes[a]; })
        .map(function (k) { return k + ' ' + e.pts.dayTypes[k] + '回'; }).join('・');
      var fill = function (t) {
        return t.replace('{day}', sc.day).replace('{base}', sc.base == null ? '–' : sc.base + '点')
          .replace('{days}', CONFIG.baselineDays).replace('{detail}', detail || 'なし');
      };
      var scoreText = '安全スコア：' + (sc.base == null ? '–' : sc.base) + ' → ' + sc.day + '点';
      var scoreWarn = sc.day < S.okScore;
      var scoreBetter = !scoreWarn && sc.base != null && sc.base < S.okScore;
      if (scoreWarn) {
        e.status = 'warn';
        e.changes.push({ trend: 'up', text: scoreText + (detail ? '（' + detail + '）' : '') });
        lines.push(fill(S.warnComment));
      } else if (scoreBetter) {
        if (e.status !== 'warn') e.status = 'better';
        e.changes.push({ trend: 'down', text: scoreText });
        lines.push(fill(S.betterComment));
      } else if (critDay) {
        if (e.status === 'good') e.status = 'flat';
        lines.push(fill(S.noteComment));
      }
    }
    if (critDay && allZero && !lines.length) allZero = false;   // 重大な警報があった日は「記録がありませんでした」と言わない

    // 連続運転時間の休憩不足は、ほかの判定より優先して「注意」にする
    var driveOver = !!(e.drive && e.drive.exceeded);
    if (driveOver) {
      e.status = 'warn';
      e.changes.unshift({ trend: 'up', text: '連続運転：最長 ' + fmtDur(e.drive.maxMin) + driveTxt('（{h}を超えて休憩不足）') });
      lines.unshift(driveTxt(CONFIG.driveComment).replace('{max}', fmtDur(e.drive.maxMin)));
    }
    if (!lines.length) lines.push(noBase ? CONFIG.noBaseComment : allZero ? CONFIG.goodComment : CONFIG.steadyComment);
    if (e.lowData && !driveOver) lines.push(CONFIG.lowDataComment);
    e.templateComment = lines.join('\n');
    return e;
  }

  // ===== 画面 =============================================================
  function createApp() {
    var api, state, current = null, loading = false;

    function storeKey(row) { return 'tenkoReport:' + $('tk-date').value + ':' + $('tk-unit').value + ':' + row.id; }
    function noteOf(row) {
      var saved = store.get(storeKey(row)) || {};
      return {
        comment: typeof saved.comment === 'string' ? saved.comment : row.templateComment,
        edited: typeof saved.comment === 'string' && saved.comment !== row.templateComment,
        checked: !!saved.checked
      };
    }
    function saveNote(row, patch) {
      var k = storeKey(row);
      var cur = store.get(k) || {};
      Object.keys(patch).forEach(function (p) { cur[p] = patch[p]; });
      store.set(k, cur);
    }

    function showMsg(text, isErr) {
      var el = $('tk-msg');
      el.hidden = !text;
      el.textContent = text || '';
      el.className = 'tk-msg' + (isErr ? ' err' : '');
    }

    // ルールが割り当たっていない項目（モービルアイ未導入など）
    function unsetKeys() {
      var u = {};
      (current && current.diag || []).forEach(function (d) { if (!d.ruleIds.length) u[d.key] = 1; });
      return u;
    }

    // モービルアイの4項目は1つの列にまとめて表示（列が増えすぎないように）
    function meCellHtml(r) {
      if (!showMe) return '';   // モービルアイを表示しない時は列ごと出さない
      var unset = unsetKeys();
      var me = r.cats.filter(function (c) { return c.group === 'me'; });
      if (!me.length) return '<td></td>';
      return '<td class="tk-me">' + me.map(function (c) {
        if (unset[c.key]) return '<div class="tk-me-line na">' + esc(c.short) + '<span>—</span></div>';
        var arrow = c.trend === 'up' ? ' ▲' : c.trend === 'down' ? ' ▼' : '';
        return '<div class="tk-me-line ' + c.trend + '" title="' + esc(c.label + '：' + fmt1(c.dayRate) + '/100km（平均 ' + fmt1(c.baseRate) + '）') + '">' +
          esc(c.short) + '<span><b>' + c.day + '</b>回' + arrow + '</span></div>';
      }).join('') + '</td>';
    }

    // スコア減点の警報の列（衝突警告・衝突検知・視線下向き・脇見・居眠りを1列に縦に並べる。見た目はモービルアイの列と同じ）
    function showSc() { return !!(current && current.hasScore) && !hiddenCats.sc; }
    function scCellHtml(r) {
      if (!showSc()) return '';
      if (!r.sc) return '<td></td>';
      return '<td class="tk-me tk-sc">' + r.sc.map(function (c) {
        var arrow = c.trend === 'up' ? ' ▲' : c.trend === 'down' ? ' ▼' : '';
        return '<div class="tk-me-line ' + c.trend + (c.day ? '' : ' zero') + '" title="' + esc(c.label + '：前日 ' + c.day + '回（' + fmt1(c.dayRate) + '/100km）・平均 ' + fmt1(c.baseRate) + '/100km') + '">' +
          esc(c.short) + '<span><b>' + c.day + '</b>回' + arrow + '</span></div>';
      }).join('') + '</td>';
    }

    function cellHtml(c) {
      if (unsetKeys()[c.key]) return '<td class="tk-cell na" title="' + esc(c.label) + 'のルールが見つかりません（上の「判定に使うルール」で選べます）"><div class="cnt">—</div></td>';
      var arrow = c.trend === 'up' ? '<span class="tk-arrow">▲</span>' : c.trend === 'down' ? '<span class="tk-arrow">▼</span>' : '';
      return '<td class="tk-cell ' + c.trend + '">' +
        '<div class="cnt">' + c.day + '<small>回</small>' + arrow + '</div>' +
        '<div class="rate">' + fmt1(c.dayRate) + ' /100km</div>' +
        '<div class="rate">平均 ' + fmt1(c.baseRate) + '</div></td>';
    }

    // 連続運転時間の列（前日の最長の連続運転と、4時間を超えた休憩不足）
    function driveCellHtml(r) {
      var d = r.drive;
      if (!d) return '<td class="tk-drive na" title="走行の終了時刻が分からないため計算できません">—</td>';
      return '<td class="tk-drive ' + (d.exceeded ? 'over' : 'ok') + '" title="前日の運転合計 ' + esc(fmtDur(d.driveMin)) + '">' +
        '<div class="cnt">' + esc(fmtDur(d.maxMin)) + '</div>' +
        '<div class="rate">最長の連続運転</div>' +
        (d.exceeded ? '<div class="tk-drive-flag">⚠ 休憩不足</div>' : '<div class="tk-drive-okflag">休憩OK</div>') + '</td>';
    }

    // 「対象」の名前の出し方：車両番号／ドライバー名（集計のしかたは変えず、名前だけ切り替える。このブラウザに保存）
    var LABEL_STORE_KEY = 'tenkoReport:labelBy';
    var labelBy = store.get(LABEL_STORE_KEY) === 'driver' ? 'driver' : 'device';
    // 前日にその行で使われた車両・ドライバーの名前の一覧
    function namesOf(r, kind) {
      var map = {};
      if (kind === 'driver') current.users.forEach(function (u) { map[u.id] = u.name; });
      else current.vehicleOpts.forEach(function (d) { map[d.id] = d.name; });
      return Object.keys(kind === 'driver' ? r.drvs : r.devs).map(function (id) { return map[id] || id; })
        .sort(function (a, b) { return String(a).localeCompare(String(b), 'ja'); });
    }
    // main：大きく出す名前、sub：もう一方（小さく）
    function labelOf(r) {
      var drv = namesOf(r, 'driver'), dev = namesOf(r, 'device');
      var drvText = drv.length ? drv.join('、') : 'ドライバー不明';
      var devText = dev.join('、') || r.name;
      return labelBy === 'driver' ? { main: drvText, sub: devText, unknown: !drv.length } : { main: devText, sub: drv.length ? drvText : '', unknown: false };
    }
    function syncLabelSwitch() {
      Array.prototype.forEach.call(document.querySelectorAll('#tk-labelby button'), function (b) {
        var on = b.getAttribute('data-label') === labelBy;
        b.classList.toggle('on', on); b.setAttribute('aria-pressed', on ? 'true' : 'false');
      });
    }

    // センター戻りの列：前日にセンター（拠点）に戻った回数と時刻、7日間の平均
    function backCellHtml(r) {
      var x = r.runs;
      if (!x) return '<td class="tk-back na" title="センター（夜に止めている場所）が分からないため数えられません">—</td>';
      var hm = function (t) { var d = new Date(t); return d.getHours() + ':' + pad(d.getMinutes()); };
      var place = x.fixed ? CONFIG.runs.center.name : '拠点（夜に止めている場所）';
      return '<td class="tk-back" title="' + esc(place) + 'を出て' + CONFIG.runs.minAwayKm + 'km以上走り、戻ってきた回数（輸送回数 ' + x.day + '回）">' +
        '<div class="cnt">' + x.back + '<small>回</small></div>' +
        (x.backAt.length ? '<div class="tk-back-at">' + x.backAt.map(hm).join('・') + '</div>' : '') +
        '<div class="rate">' + CONFIG.baselineDays + '日平均 ' + (x.backBase == null ? '–' : x.backBase.toFixed(1)) + '回</div>' +
        (x.open ? '<div class="tk-back-open" title="その日の最後の配送のあと、センターに戻らずに運行を終えています（この便も輸送回数には1回と数えています）">最後はセンター外で終了</div>' : '') + '</td>';
    }

    // 安全スコアの列（前日と7日間。ヒートマップダッシュボードと同じ計算）
    function scoreCellHtml(r) {
      var s = r.score;
      if (!s) return '<td class="tk-score na" title="スコアに使う警報（脇見・スマホ使用・居眠り・衝突・速度超過など）のルールが見つからないため計算できません">—</td>';
      var drop = s.base != null && s.day <= s.base - 10;   // 普段より10点以上低い
      var b = scoreBreak(r);
      return '<td class="tk-score" title="' + esc(b.text) + '">' +
        '<div class="cnt ' + scoreCls(s.day) + '">' + s.day + '<small>点</small>' + (drop ? '<span class="tk-arrow">▼</span>' : '') + '</div>' +
        '<div class="rate">' + CONFIG.baselineDays + '日 ' + (s.base == null ? '–' : s.base + '点') + '</div>' + b.html + '</td>';
    }
    // 安全スコアの減点ポイントの内訳（前日）：警報 回数×1回のポイント＝ポイント、合計、走行距離、100kmあたり
    function scoreBreak(r) {
      var S = CONFIG.score, w = {};
      S.types.forEach(function (t) { if (t.label && w[t.label] == null) w[t.label] = t.w; });
      var p = r.pts || {}, n = p.dayTypes || {}, pt = p.dayPts || {};
      var items = Object.keys(n).map(function (k) { return { label: k, n: n[k], w: w[k], pts: pt[k] || 0 }; })
        .sort(function (a, b) { return b.pts - a.pts || b.n - a.n; });
      var total = p.day || 0, km = r.dayKm || 0, calcKm = Math.max(km, S.minKm);
      var per = total / calcKm * 100;
      var kmText = Math.round(km) + 'km' + (km < S.minKm ? '（' + S.minKm + 'kmとして計算）' : '');
      if (!items.length) {
        return { html: '<div class="tk-sbrk none">減点なし</div>', text: '前日の減点ポイント：なし（' + kmText + '）' };
      }
      var line = function (x) { return x.label + ' ' + x.n + '回×' + x.w + '＝' + x.pts; };
      var html = '<ul class="tk-sbrk">' + items.map(function (x) { return '<li>' + esc(line(x)) + '</li>'; }).join('') +
        '<li class="tot">計 ' + total + 'pt ／ ' + esc(kmText) + '</li>' +
        '<li class="tot">100kmあたり ' + fmt1(per) + 'pt</li></ul>';
      var text = '前日の減点ポイント：' + items.map(line).join('、') + '。合計 ' + total + 'pt ／ 走行 ' + kmText +
        ' → 100kmあたり ' + fmt1(per) + 'pt → ' + r.score.day + '点（100 × e^(−' + fmt1(per) + '÷20)）';
      return { html: html, text: text };
    }
    // 燃費の列（前日と7日間の平均。km/L）
    function fuelCellHtml(r) {
      var f = r.fuel;
      if (!f) return '<td class="tk-fuel na" title="燃料の使用量のデータがありません（車両が燃料データに対応していない場合など）">—</td>';
      var worse = f.day != null && f.base != null && f.day < f.base * 0.85;   // 普段より15%以上悪い
      return '<td class="tk-fuel' + (worse ? ' worse' : '') + '" title="燃料使用量の累計（' + esc(CONFIG.fuel.diagId) + '）の1日の差から計算">' +
        '<div class="cnt">' + (f.day == null ? '–' : f.day.toFixed(2)) + '<small>km/L</small>' + (worse ? '<span class="tk-arrow">▼</span>' : '') + '</div>' +
        '<div class="rate">' + CONFIG.baselineDays + '日平均 ' + (f.base == null ? '–' : f.base.toFixed(2)) + '</div></td>';
    }

    // 車両・ドライバーのプルダウンで絞った行（KPI・一覧・CSVの対象）
    function filteredRows() {
      var fDev = $('tk-fdev').value, fDrv = $('tk-fdrv').value;
      return current.rows.filter(function (r) {
        return (!fDev || r.devs[fDev]) && (!fDrv || r.drvs[fDrv]);
      });
    }

    function fillSelect(sel, allLabel, opts) {
      var keep = sel.value;
      sel.innerHTML = '<option value="">' + esc(allLabel) + '</option>' + opts.map(function (o) {
        return '<option value="' + esc(o.id) + '">' + esc(o.label || o.name) + '</option>';
      }).join('');
      sel.value = opts.some(function (o) { return o.id === keep; }) ? keep : '';
    }

    function populateFilters() {
      fillSelect($('tk-fdev'), 'すべての車両', current.vehicleOpts);
      fillSelect($('tk-fdrv'), 'すべてのドライバー', driverOptionsForGroup());
    }

    // 選んだグループ（配下の階層を含む）に所属するドライバーだけを候補にする。
    // グループ未選択、または所属するドライバーが1人もいない時は、期間内に運行したドライバーを候補にする
    function driverOptionsForGroup() {
      var gid = $('tk-group').value;
      if (!gid || !groupById[gid]) return current.driverOpts;
      var sub = {};
      (function walk(id) {
        if (sub[id] || !groupById[id]) return;
        sub[id] = 1;
        (groupById[id].children || []).forEach(function (c) { walk(c.id); });
      })(gid);
      var now = Date.now();
      var inGroup = current.users.filter(function (u) {
        if (u.activeTo && new Date(u.activeTo).getTime() < now) return false;   // 無効化済みのユーザーは除く
        return u.companyGroups.some(function (g) { return sub[idOf(g)]; });
      }).sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'ja'); });
      return inGroup.length ? inGroup : current.driverOpts;
    }

    var GROUP_STORE_KEY = 'tenkoReport:group';
    var groupsLoaded = false;
    var groupById = {};

    // MyGeotab が最初から持つシステムのグループ（Asset Type、燃料種別など）は
    // ID が「Group…Id」の形。御社で作ったグループはランダムなID（例: b27A5）なので、これで見分ける
    var SYSTEM_GROUP = /^Group[A-Za-z]+Id$/;

    // 御社で作ったグループだけを、会社グループ配下のツリー順に並べ、階層を字下げで表す
    function groupOptions(groups) {
      var byId = {};
      groups.forEach(function (g) { byId[g.id] = g; });
      var byName = function (a, b) { return String(a.name).localeCompare(String(b.name), 'ja'); };
      if (!byId.GroupCompanyId) {
        return groups.filter(function (g) { return !SYSTEM_GROUP.test(g.id); }).sort(byName)
          .map(function (g) { return { id: g.id, label: g.name || g.id }; });
      }
      var out = [], seen = {};
      (function walk(id, depth) {
        if (seen[id] || !byId[id]) return;
        seen[id] = 1;
        var isRoot = id === 'GroupCompanyId';
        if (!isRoot && SYSTEM_GROUP.test(id)) return;   // システムのグループは配下ごと除外
        if (!isRoot) out.push({ id: id, label: Array(depth + 1).join('　') + (byId[id].name || id) });
        (byId[id].children || []).map(function (c) { return byId[c.id]; }).filter(Boolean).sort(byName)
          .forEach(function (k) { walk(k.id, isRoot ? 0 : depth + 1); });
      })('GroupCompanyId', 0);
      return out;
    }

    var rulesCache = null;
    // モービルアイを表示するか（このブラウザに保存。初期値は表示する）
    var SHOWME_STORE_KEY = 'tenkoReport:showMobileye';
    var showMe = store.get(SHOWME_STORE_KEY) !== false;
    function syncMeHeader() { $('th-me').hidden = !showMe; applyHeaderDefs(); }
    function syncDriveHeader() { applyHeaderDefs(); }

    // ===== 判定に使うルールのプルダウンの説明（マウスを乗せると出る） =====
    // kind：std（標準ルール）／new（名前に「(New)」が付く GPS版のルール）／auto（自動で選んだルール）／custom（その他のルール）
    var NEW_RULE = /[\(（]\s*new\s*[\)）]/i;
    var SENSOR_KEYS = { brake: 1, accel: 1, corner: 1 };   // 標準ルールが加速度センサーで検知する項目
    // 自動で選んだルール名の並べ方。Shield+ は「MEシールド＋（PDZ R_REAR BACK+PCW R_REAR BACK+…）」と短くまとめる
    function autoNamesText(key, names) {
      if (key !== 'shield') return names.join('＋');
      return 'MEシールド＋（' + names.map(function (n) { return String(n).replace(/^\s*MEシールドプラス\s*/, ''); }).join('+') + '）';
    }
    function ruleTip(key, kind, names) {
      var head = '「' + names + '」：';
      var tail = '\n※ルールを切り替えると件数の出方が変わるため、過去との比較は切り替えた日以降で見てください。';
      if (kind === 'std') {
        return head + 'MyGeotab の標準ルールです。' + (SENSOR_KEYS[key]
          ? '車載器の加速度センサーで検知します。しきい値は MyGeotab のルール設定で決まります。段差などの衝撃に反応することがあります。'
          : '条件は MyGeotab のルール画面で確認できます。');
      }
      if (kind === 'new') {
        return head + 'GPS版のルールです（名前に「(New)」が付くもの）。' + (key === 'speed'
          ? '制限速度を20%以上超えた状態が5秒を超えると記録します（条件は変更できません）。'
          : 'GPSの位置の動きから計算し、しきい値は車種に合わせて自動で決まります。' +
            '段差などによる誤検知が少ない一方、軽めの操作も拾うため件数は標準より多めに出ます。') +
          '\n※最初はオフになっています。MyGeotab のルール画面で有効にしていないと0件になります。' + tail;
      }
      if (kind === 'auto') {
        return head + 'ルール名から自動で選んだルールです（いくつかある時は合計して数えます）。1つに決めたい時は、このプルダウンで選んでください。';
      }
      return head + 'MyGeotab で作成・追加されたルールです。条件は MyGeotab のルール画面で確認してください。' + tail;
    }

    // ===== 列の見出しの定義 =====
    // 見出しにマウスを乗せると出る説明（title）と、表の下の「各項目の定義」を同じ文面で作る
    var ruleNamesByKey = {};   // 項目ごとの判定に使うルール名（renderDiag で更新）
    function headerDefs() {
      var out = [];
      Array.prototype.forEach.call(document.querySelectorAll('#tenko th[id^="th-cat"]'), function (th) {
        var key = th.getAttribute('data-key'), c = mainCatCfgs().filter(function (x) { return x.key === key; })[0];
        if (!c) return;
        var rules = ruleNamesByKey[key];
        out.push({ th: th, label: c.label, per100: true, text: (CONFIG.defs[key] || c.label + 'の回数') + '（前日）。' +
          (rules ? '判定に使うルール：' + rules + '。' : '') });
      });
      out.push({ th: $('th-drive'), label: '連続運転', text: driveTxt('休憩をはさまずに続けて運転した、前日の最長の時間。' +
        '{unit}分以上の停車を休憩として足し合わせ、{h}ごとに合計{brk}分以上の休憩がなければ「休憩不足」です。') });
      var place = current && current.center ? 'センター「' + CONFIG.runs.center.address + '」' : 'センター（拠点）';
      out.push({ th: $('th-back'), label: 'センター戻り', text: place + 'を出て' + CONFIG.runs.minAwayKm + 'km以上走り、戻ってきた前日の回数と、戻った時刻。' +
        '「' + CONFIG.baselineDays + '日平均」は過去' + CONFIG.baselineDays + '日間の1日あたりの回数です。' });
      if (!$('th-sc').hidden) {
        var wOf = {}; CONFIG.score.types.forEach(function (t) { if (t.label && wOf[t.label] == null) wOf[t.label] = t.w; });
        out.push({ th: $('th-sc'), label: 'スコア減点の警報', text: '安全スコアを下げる警報（カメラ・車両の機器）の、前日の回数（1回あたりの減点）：' +
          CONFIG.score.cols.map(function (c) { return c.label + '（' + wOf[c.label] + '）'; }).join('・') +
          '。脇見は2秒以上だけ数えます。スマホ・速度超過も減点しますが、別の列にあります。▲▼は過去' + CONFIG.baselineDays + '日間と比べた増減で、判定（注意・改善）には安全スコアとして反映します。' });
      }
      out.push({ th: $('th-score'), label: '安全スコア', text: 'ヒートマップダッシュボードと同じ安全スコア（100点満点）。危険度の高い警報と速度超過の回数を、走行100kmあたりに直して減点します。' +
        '「' + CONFIG.baselineDays + '日」は過去' + CONFIG.baselineDays + '日間のスコア。点数の下に、前日の減点ポイントの内訳（警報 回数×1回のポイント）と、走行距離・100kmあたりのポイントを表示します。1回あたりのポイントは表の下の「安全スコアの内訳」を見てください。' });
      out.push({ th: $('th-fuel'), label: '燃費', text: '前日の燃費（km/L）＝走行距離÷燃料使用量。燃料使用量は、燃料の累計の1日の差から計算します。' +
        '「' + CONFIG.baselineDays + '日平均」は過去' + CONFIG.baselineDays + '日間の燃費です。' });
      if (!$('th-me').hidden) out.push({ th: $('th-me'), label: 'モービルアイ', text: 'モービルアイの警報（追突・車間・車線逸脱・歩行者）の前日の回数と、走行100kmあたりの回数・過去' + CONFIG.baselineDays + '日間の平均です。' });
      return out;
    }
    function applyHeaderDefs() {
      var defs = headerDefs();
      var per100 = '「/100km」は走行100kmあたりの回数、「平均」は過去' + CONFIG.baselineDays + '日間の100kmあたりの回数です。';
      defs.forEach(function (d) { d.th.title = d.text + (d.per100 ? per100 : ''); d.th.classList.add('tk-th-def'); });
      var dl = $('tk-defs');
      if (dl) dl.innerHTML = defs.map(function (d) { return '<dt>' + esc(d.label) + '</dt><dd>' + esc(d.text) + '</dd>'; }).join('') +
        '<dt>回数の列の見方</dt><dd>' + esc('急ブレーキ〜アイドリングの列は、大きい数字が前日の回数。' + per100) + '</dd>';
    }

    // 表示する項目（急ブレーキ・急加速など。モービルアイ以外）。外した項目は一覧・判定・グラフ・月次レポートに使わない。
    // このブラウザに、外した項目のキーを保存（初期値はすべて表示）
    var HIDECATS_STORE_KEY = 'tenkoReport:hiddenCats';
    var hiddenCats = {};
    (store.get(HIDECATS_STORE_KEY) || []).forEach(function (k) { hiddenCats[k] = 1; });
    function mainCatCfgs() { return CONFIG.categories.filter(function (c) { return c.group !== 'me'; }); }
    // 項目の列の見出し。keys（表示する項目のキー）の順ではなく CONFIG.categories の順に、「連続運転」の前に並べる
    function syncCatHeaders(keys) {
      var want = {};
      (keys || mainCatCfgs().filter(function (c) { return !hiddenCats[c.key]; }).map(function (c) { return c.key; }))
        .forEach(function (k) { want[k] = 1; });
      Array.prototype.forEach.call(document.querySelectorAll('#tenko th[id^="th-cat"]'), function (th) { th.remove(); });
      mainCatCfgs().filter(function (c) { return want[c.key]; }).forEach(function (c, i) {
        var th = document.createElement('th');
        th.id = 'th-cat' + i; th.textContent = c.label; th.setAttribute('data-key', c.key);
        $('th-drive').parentNode.insertBefore(th, $('th-drive'));
      });
      applyHeaderDefs();
    }
    // チェックを続けて変えても、少し待ってから1回だけ読み込み直す（読み込み中なら終わってから）
    var reloadTimer = null;
    function reloadSoon() {
      clearTimeout(reloadTimer);
      reloadTimer = setTimeout(function again() {
        if (loading) { reloadTimer = setTimeout(again, 300); return; }
        load();
      }, 600);
    }

    // 集計に使う項目とルール。ルールが未指定（モービルアイなど）の項目は、
    // 名前が「ME…」で項目のキーワードに合うルールを自動で全部使う（例：車線逸脱の右・左を合算）
    function categoriesFor(groupId) {
      return activeCategories(groupId).filter(function (c) {
        return c.group === 'me' ? showMe : !hiddenCats[c.key];
      }).map(function (c) {
        var cfg = CONFIG.categories.filter(function (x) { return x.key === c.key; })[0];
        if (!c.overridden && !c.ruleIds.length && rulesCache && cfg.hint) {
          // モービルアイの項目は「ME…」のルールから、それ以外（カメラの警報）は「ME…」以外のルールから探す
          var isMe = cfg.group === 'me';
          c.ruleIds = rulesCache.filter(function (r) {
            var n = r.name || '';
            // Shield+ のルールは「MEシールドプラス」の項目だけで数える
            if (cfg.shieldOnly) return CONFIG.shieldRule.test(n) && ruleFitsGroup(r);
            if (isMe && CONFIG.shieldRule.test(n)) return false;
            return CONFIG.meRule.test(n) === isMe && cfg.hint.test(n) && ruleFitsGroup(r);
          }).map(function (r) { return r.id; });
          c.auto = true;
        }
        return c;
      });
    }

    function loadGroups() {
      if (groupsLoaded) return Promise.resolve();
      return multiCall(api, [['Get', { typeName: 'Group' }], ['Get', { typeName: 'Rule' }]]).then(function (res) {
        groupsLoaded = true;
        rulesCache = res[1] || [];
        (res[0] || []).forEach(function (g) { groupById[g.id] = g; });
        fillSelect($('tk-group'), 'すべて', groupOptions(res[0] || []));
        var saved = store.get(GROUP_STORE_KEY);
        if (saved && Array.prototype.some.call($('tk-group').options, function (o) { return o.value === saved; })) {
          $('tk-group').value = saved;
        }
      }).catch(function () { /* グループが取れなくても一覧は表示する */ });
    }

    function render() {
      if (!current) return;
      var filter = $('tk-filter').value;
      var all = current.rows;
      var rows = filteredRows();
      var counts = { warn: 0, better: 0, checked: 0 };
      rows.forEach(function (r) {
        if (r.status === 'warn') counts.warn++;
        if (r.status === 'better') counts.better++;
        if (noteOf(r).checked) counts.checked++;
      });
      $('k-total').textContent = rows.length;
      $('k-warn').textContent = counts.warn;
      $('k-better').textContent = counts.better;
      $('k-checked').textContent = counts.checked + ' / ' + rows.length;
      // 見出しを、いま読み込んであるデータの項目に合わせる
      syncCatHeaders((current.diag || []).filter(function (d) { return d.group !== 'me'; }).map(function (d) { return d.key; }));
      $('th-sc').hidden = !showSc(); applyHeaderDefs();

      var shown = rows.filter(function (r) {
        if (filter === 'changed') return r.status === 'warn' || r.status === 'better';
        if (filter === 'unchecked') return !noteOf(r).checked;
        return true;
      });

      var html = shown.map(function (r) {
        var n = noteOf(r);
        var idx = all.indexOf(r);
        var lb = labelOf(r);
        var changes = r.changes.length
          ? '<ul class="tk-changes">' + r.changes.map(function (c) { return '<li class="' + c.trend + '">' + esc(c.text) + '</li>'; }).join('') + '</ul>'
          : '<span class="tk-none">—</span>';
        return '<tr class="st-' + r.status + (n.checked ? ' is-checked' : '') + '" data-idx="' + idx + '">' +
          '<td><button type="button" class="tk-name tk-name-link" title="過去' + (CONFIG.baselineDays + 1) + '日間のグラフを表示">' + esc(lb.main) + '</button>' +
          (lb.sub ? '<div class="tk-sublabel' + (lb.unknown ? ' unknown' : '') + '">' + (labelBy === 'driver' ? '車両：' : 'ドライバー：') + esc(lb.sub) + '</div>' : '') +
          '<div class="tk-km"><span class="lbl">前日</span><b>' + Math.round(r.dayKm).toLocaleString('ja-JP') + '</b> km</div>' +
          '<div class="tk-km"><span class="lbl">' + CONFIG.baselineDays + '日計</span><b>' + Math.round(r.baseKm).toLocaleString('ja-JP') + '</b> km' +
          '<span class="avg">（平均 ' + Math.round(r.baseKm / CONFIG.baselineDays).toLocaleString('ja-JP') + 'km/日）</span></div>' +
          '</td>' +
          r.cats.filter(function (c) { return c.group !== 'me'; }).map(cellHtml).join('') + driveCellHtml(r) + backCellHtml(r) + scCellHtml(r) + scoreCellHtml(r) + fuelCellHtml(r) + meCellHtml(r) +
          '<td><span class="tk-badge ' + r.status + '">' + STATUS[r.status].label + '</span></td>' +
          '<td>' + changes + '</td>' +
          '<td><textarea class="tk-comment' + (n.edited ? ' edited' : '') + '" aria-label="' + esc(r.name) + 'の点呼コメント">' + esc(n.comment) + '</textarea>' +
          '<div class="print-only">' + esc(n.comment) + '</div>' +
          '<button type="button" class="tk-reset"' + (n.edited ? '' : ' hidden') + '>定型コメントに戻す</button></td>' +
          '<td><input type="checkbox" class="tk-check" aria-label="' + esc(r.name) + 'を確認済にする"' + (n.checked ? ' checked' : '') + '></td>' +
          '</tr>';
      }).join('');

      $('tk-body').innerHTML = html || '<tr><td colspan="' + document.querySelectorAll('#tenko .tk-table thead th').length + '" class="tk-none">表示する対象がありません。</td></tr>';
      Array.prototype.forEach.call(document.querySelectorAll('#tenko .tk-comment'), autoGrow);
    }

    // ===== 過去8日間のグラフ（ポップアップ）=================================
    var WEEK = ['日', '月', '火', '水', '木', '金', '土'];
    var CHART = { past: '#86b6ef', target: '#2a78d6', grid: '#e6e9ef', axis: '#c5cfdc', ink: '#1c2533', muted: '#5f6b7a' };

    // 目盛りが整数のきりのいい値になるよう最大値と間隔を決める
    function niceScale(maxV, integer) {
      if (maxV <= 0) return { max: integer ? 1 : 10, step: integer ? 1 : 5 };
      if (integer && maxV <= 4) return { max: maxV, step: 1 };
      var raw = maxV / 4, mag = Math.pow(10, Math.floor(Math.log(raw) / Math.LN10));
      var step = [1, 2, 5, 10].map(function (m) { return m * mag; }).filter(function (s) { return s >= raw; })[0];
      if (integer) step = Math.max(1, Math.round(step));
      return { max: Math.ceil(maxV / step) * step, step: step };
    }

    function barPath(x, y, w, h) {   // 上端だけ角丸（4px）、下端は基準線に接地
      var r = Math.min(4, h, w / 2);
      return 'M' + x + ',' + (y + h) + 'V' + (y + r) + 'Q' + x + ',' + y + ' ' + (x + r) + ',' + y +
        'H' + (x + w - r) + 'Q' + (x + w) + ',' + y + ' ' + (x + w) + ',' + (y + r) + 'V' + (y + h) + 'Z';
    }

    // 1指標×8日の棒グラフ。前日だけ濃い青、比較の7日間は薄い青
    // digits：小数の桁数（燃費など）。値が null の日は棒を出さず「データなし」
    function weekChart(rawValues, days, unit, integer, digits) {
      var W = 320, H = 128, ml = 34, mr = 8, mt = 16, mb = 30;   // 推移のポップアップをコンパクトにするため、高さを低めに
      var values = rawValues.map(function (v) { return v == null ? 0 : v; });
      var fmtV = function (i) {
        var v = rawValues[i];
        return v == null ? 'データなし' : (integer ? v : digits ? v.toFixed(digits) : Math.round(v)) + unit;
      };
      var pw = W - ml - mr, ph = H - mt - mb, n = values.length, band = pw / n, bw = Math.max(6, band - 8);
      var sc = niceScale(Math.max.apply(null, values), integer);
      var Y = function (v) { return mt + ph - v / sc.max * ph; };
      var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" class="tk-chart" role="img">';
      for (var t = 0; t <= sc.max + 1e-9; t += sc.step) {
        s += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + Y(t) + '" y2="' + Y(t) + '" stroke="' + (t === 0 ? CHART.axis : CHART.grid) + '" stroke-width="1"/>' +
          '<text x="' + (ml - 6) + '" y="' + (Y(t) + 3.5) + '" text-anchor="end" font-size="10" fill="' + CHART.muted + '">' + (Math.round(t * 10) / 10) + '</text>';
      }
      values.forEach(function (v, i) {
        var x = ml + i * band + (band - bw) / 2, last = i === n - 1;
        var h = Y(0) - Y(v);
        if (v > 0) s += '<path d="' + barPath(x, Y(v), bw, Math.max(h, 1)) + '" fill="' + (last ? CHART.target : CHART.past) + '"/>';
        if (last) {   // 値ラベルは前日だけ（全部に付けると読みにくい）
          s += '<text x="' + (x + bw / 2) + '" y="' + (Y(v) - 5) + '" text-anchor="middle" font-size="11" font-weight="700" fill="' + CHART.ink + '">' +
            (rawValues[i] == null ? '–' : integer ? v : digits ? v.toFixed(digits) : Math.round(v)) + '</text>';
        }
        s += '<text x="' + (ml + i * band + band / 2) + '" y="' + (H - mb + 14) + '" text-anchor="middle" font-size="10" ' +
          (last ? 'font-weight="700" fill="' + CHART.ink + '"' : 'fill="' + CHART.muted + '"') + '>' + (last ? '前日' : days[i].short) + '</text>' +
          '<text x="' + (ml + i * band + band / 2) + '" y="' + (H - mb + 26) + '" text-anchor="middle" font-size="9" fill="' + CHART.muted + '">' + days[i].wd + '</text>';
        // マウスを乗せた時の当たり判定（棒より広く、プロットの高さいっぱい）
        // クリックすると、その日だけの軌跡・警報をヒートマップダッシュボードで開く（data-day：0＝最初の日）
        s += '<rect class="tk-hit" data-day="' + i + '" x="' + (ml + i * band) + '" y="' + mt + '" width="' + band + '" height="' + ph + '" fill="transparent" ' +
          'data-tip="' + esc(days[i].label + '：' + fmtV(i) + '（クリックでこの日の地図）') + '"/>';
      });
      return s + '</svg>';
    }

    function openChart(row) {
      var n = CONFIG.baselineDays + 1;
      var days = [];
      for (var i = 0; i < n; i++) {
        var d = addDays(current.baseStart, i);
        days.push({ short: md(d), wd: WEEK[d.getDay()], label: md(d) + '（' + WEEK[d.getDay()] + '）' + (i === n - 1 ? '・前日' : '') });
      }
      var panel = function (title, sub, svg) {
        return '<section class="tk-mpanel"><h3>' + esc(title) + '</h3><p class="tk-msub">' + sub + '</p>' + svg + '</section>';
      };
      chartRow = row;
      var html = '<div class="tk-mlink"><button type="button" id="tk-to-heatmap" class="tk-btn tk-primary">ヒートマップで軌跡と警報の場所を見る</button>' +
        '<span class="tk-msub">ヒートマップダッシュボードを、この' + (current.unit === 'driver' ? 'ドライバー' : '車両') + 'と ' +
        md(current.baseStart) + '〜' + md(current.dayStart) + '（' + n + '日間）で絞り込んで開きます。' +
        '<b>グラフの棒をクリックすると、その日だけ</b>の軌跡と警報を表示します</span></div>' +
        '<div class="tk-mgrid">' +
        panel('走行距離', '前日 ' + Math.round(row.dayKm) + ' km ／ 7日計 ' + Math.round(row.baseKm) + ' km',
          weekChart(row.kmByDay, days, ' km', false));
      // 輸送回数（センターを出て配送し、戻った回数。戻らずに終わった便も1回）
      if (row.runs) {
        html += panel('輸送回数（回）', '前日 ' + row.runs.day + '回（センター戻り ' + row.runs.back + '回）・' + CONFIG.baselineDays + '日平均 ' +
          (row.runs.base == null ? '–' : row.runs.base.toFixed(1)) + '回（運行した日の平均）', weekChart(row.runs.byDay, days, '回', true));
      }
      if (row.score) {
        html += panel('安全スコア（点）', '前日 ' + row.score.day + '点 ・ ' + CONFIG.baselineDays + '日 ' + (row.score.base == null ? '–' : row.score.base + '点') +
          '（危険度の高い警報と速度超過で計算・100点満点）<br>' + esc(scoreBreak(row).text), weekChart(row.score.byDay, days, '点', true));
      }
      if (row.fuel) {
        var f2 = function (v) { return v == null ? '–' : v.toFixed(2); };
        html += panel('燃費（km/L）', '前日 ' + f2(row.fuel.day) + ' km/L ・ ' + CONFIG.baselineDays + '日平均 ' + f2(row.fuel.base) + ' km/L',
          weekChart(row.fuel.byDay, days, ' km/L', false, 2));
      }
      var unset = unsetKeys();
      var cats = row.cats.filter(function (c) { return !unset[c.key]; });   // ルール未設定の項目は出さない
      // スコア減点の警報（衝突警告〜居眠り）も、グラフと表に出す（アイドリングの後、モービルアイの前）
      if (showSc() && row.sc) {
        cats = cats.filter(function (c) { return c.group !== 'me'; }).concat(row.sc).concat(cats.filter(function (c) { return c.group === 'me'; }));
      }
      cats.forEach(function (c) {
        var arrow = c.trend === 'up' ? ' <span class="tk-up">▲ 増加</span>' : c.trend === 'down' ? ' <span class="tk-down">▼ 減少</span>' : '';
        html += panel(c.label + (c.group === 'sc' ? '（回数・スコア減点）' : '（回数）'), '前日 ' + c.day + '回（' + fmt1(c.dayRate) + '/100km）・平均 ' + fmt1(c.baseRate) + '/100km' + arrow,
          weekChart(c.byDay, days, '回', true));
      });
      html += '</div>';

      // 表で見る（色だけに頼らない・数値を確認できるように）
      html += '<div class="tk-mtable-wrap"><table class="tk-mtable"><thead><tr><th>日付</th><th>走行距離</th>' + (row.runs ? '<th>輸送回数</th>' : '') +
        cats.map(function (c) { return '<th>' + esc(c.label) + '</th>'; }).join('') + '</tr></thead><tbody>';
      days.forEach(function (d, i) {
        html += '<tr' + (i === n - 1 ? ' class="is-target"' : '') + '><td>' + esc(d.label) + '</td><td>' + Math.round(row.kmByDay[i]) + ' km</td>' +
          (row.runs ? '<td>' + row.runs.byDay[i] + '回</td>' : '') +
          cats.map(function (c) { return '<td>' + c.byDay[i] + '回</td>'; }).join('') + '</tr>';
      });
      html += '</tbody></table></div>' +
        '<p class="tk-msub">棒グラフは日ごとの回数です。判定（注意・改善）は走行100kmあたりの回数で比べています。</p>';

      var lbm = labelOf(row);
      $('tk-modal-title').textContent = lbm.main + (lbm.sub ? '（' + lbm.sub + '）' : '') + '　過去' + n + '日間の推移';
      $('tk-modal-body').innerHTML = html;
      $('tk-modal').hidden = false;
      fitModal();
      $('tk-modal-close').focus();
    }

    // ポップアップの位置：MyGeotab の上のバー（グループ選択の帯）が重なってタイトルが隠れないように、
    // 画面の上から順に「ポップアップの背景が見えている最初の高さ」を調べ、その下から表示する
    function fitModal() {
      var m = $('tk-modal');
      if (m.hidden) return;
      m.style.paddingTop = ''; $('tk-modal-box').style.maxHeight = '';
      var x = Math.round(window.innerWidth / 2), top = 0;
      for (var y = 0; y < Math.min(240, window.innerHeight / 2); y += 4) {
        var el = document.elementFromPoint(x, y);
        if (el && m.contains(el)) { top = y; break; }
      }
      if (top > 0) {
        m.style.paddingTop = (top + 12) + 'px';
        $('tk-modal-box').style.maxHeight = 'calc(100vh - ' + (top + 28) + 'px)';
      }
    }
    window.addEventListener('resize', fitModal);

    function closeChart() {
      $('tk-modal').hidden = true;
      $('tk-tip').hidden = true;
    }

    // ヒートマップダッシュボードへ：車両（またはドライバー）と8日間の期間をブラウザーに書いてから、その画面に移る。
    // 2つのAdd-Inは同じサイト（github.io）にあるので、ブラウザーの保存領域を共有できる。
    var chartRow = null;
    // dayIdx を渡すと、その1日だけ（0＝8日間の最初の日、7＝前日）。渡さなければ8日間すべて
    function goHeatmap(dayIdx) {
      if (!chartRow || !current) return;
      var one = typeof dayIdx === 'number' && dayIdx >= 0;
      var from = one ? addDays(current.baseStart, dayIdx) : current.baseStart;
      var to = one ? addDays(current.baseStart, dayIdx + 1) : addDays(current.dayStart, 1);
      var req = { unit: current.unit, id: chartRow.id, name: labelOf(chartRow).main,
        from: from.getTime(), to: to.getTime(), ts: Date.now() };
      try { localStorage.setItem(CONFIG.heatmap.handoffKey, JSON.stringify(req)); } catch (e) { /* ignore */ }
      var moved = false;
      if (state && typeof state.gotoPage === 'function') {
        try { state.gotoPage(CONFIG.heatmap.page); moved = true; } catch (e) { moved = false; }
      }
      if (moved) { closeChart(); return; }
      var b = $('tk-to-heatmap');
      if ($('tk-modal-body').querySelector('.tk-mnote')) return;
      b.insertAdjacentHTML('afterend', '<p class="tk-mnote">自動で移動できませんでした。左のメニューから「ヒートマップダッシュボード」を開いてください（10分以内なら、この条件で表示されます）。</p>');
      b.disabled = true;
    }

    // 決めたセンターを使う車両：名前に groupName を含むグループ（とその下のグループ）に入っている車両だけ。
    // 戻り値は centerOf(devId) → センター or null。対象の車両が1台も無ければ null
    function centerOfFor(devices, center) {
      var want = CONFIG.runs.center && CONFIG.runs.center.groupName;
      if (!center || !want) return null;
      var inSet = {};
      var walk = function (id) {
        if (inSet[id] || !groupById[id]) return;
        inSet[id] = 1;
        (groupById[id].children || []).forEach(function (c) { walk(c.id); });
      };
      Object.keys(groupById).forEach(function (id) { if (String(groupById[id].name || '').indexOf(want) >= 0) walk(id); });
      var devs = {};
      devices.forEach(function (d) { if ((d.groups || []).some(function (g) { return inSet[idOf(g)]; })) devs[d.id] = 1; });
      if (!Object.keys(devs).length) return null;
      var f = function (devId) { return devs[devId] ? center : null; };
      f.devs = devs;
      return f;
    }

    // ===== センター（拠点）の確認 ===========================================
    // 車両ごとに「1日の最後に止まり、翌日そこから出発した場所」を調べ、同じ場所の車両をまとめて表示する
    function openCenters() {
      if (!current) return;
      var C = current.center, R = C ? CONFIG.runs.center.radiusM : CONFIG.runs.baseRadiusM;
      var bases = current.detected || current.bases || {};   // 車両ごとに自動で見つけた「夜に止めている場所」
      var groups = groupBases(bases);
      // 決めたセンターがある時は、その近くの場所を先頭（＝センター）にする
      if (C) {
        groups.sort(function (a, b) { return (distM(a, C) <= R ? 0 : 1) - (distM(b, C) <= R ? 0 : 1) || b.devs.length - a.devs.length; });
        if (!groups.length || distM(groups[0], C) > R) groups.unshift({ lat: C.lat, lon: C.lon, devs: [], fixed: true });
      }
      var nameOf = {};
      current.vehicleOpts.forEach(function (d) { nameOf[d.id] = d.name; });
      var ran = {};   // 対象の車両：グループを選んでいればその全車両、選んでいなければ期間内に走った車両
      if ($('tk-group').value) current.vehicleOpts.forEach(function (d) { ran[d.id] = 1; });
      current.rows.forEach(function (r) { Object.keys(r.kmDevDay || {}).forEach(function (d) { ran[d] = 1; }); });
      Object.keys(bases).forEach(function (d) { ran[d] = 1; });
      var drove = {};
      current.rows.forEach(function (r) { Object.keys(r.kmDevDay || {}).forEach(function (d) { drove[d] = 1; }); });
      var devIds = Object.keys(ran).sort(function (a, b) { return String(nameOf[a] || a).localeCompare(String(nameOf[b] || b), 'ja'); });
      var gIdx = {};
      groups.forEach(function (g, i) { g.devs.forEach(function (d) { gIdx[d] = i; }); });
      var mapUrl = function (p) { return 'https://www.google.com/maps?q=' + p.lat.toFixed(6) + ',' + p.lon.toFixed(6); };
      var mark = function (i) { return '<span class="tk-cmark' + (i === 0 ? ' main' : '') + '">' + (i === 0 ? 'センター' : '候補' + (i + 1)) + '</span>'; };
      var from = current.baseStart, to = current.dayStart;

      var html = '';
      if (C) {
        html += '<div class="tk-cset"><b>設定したセンター：' + esc(C.name || '') + '</b>　' + esc(C.address || '') +
          '　<a href="' + mapUrl(C) + '" target="_blank" rel="noopener">地図で見る</a>' +
          '<div class="tk-msub">「' + esc(CONFIG.runs.center.groupName) + '」のグループの車両（' + Object.keys(current.centerOf.devs).length + '台）は、輸送回数をこのセンター（' + R + 'm以内）を出て戻った回数で数えます。' +
          'それ以外の車両は、車両ごとに自動で見つけた場所を使います。位置は住所から求めたものです。地図で位置がずれていないか確認してください。</div></div>';
      }
      html += '<p class="tk-msub">' + md(from) + '〜' + md(to) + '（' + (CONFIG.baselineDays + 1) + '日間）の走行から、車両ごとに<b>1日の最後に止まり、翌日そこから出発した場所</b>を調べ、' +
        CONFIG.runs.baseRadiusM + 'm以内の場所をまとめました。' + (C ? '設定したセンターの近く（' + R + 'm以内）の場所を「センター」としています。' : 'いちばん多くの車両が止まっている場所を「センター」としています。') + '</p>';
      if (!groups.length) {
        html += '<p class="tk-mnote">センターが見つかりませんでした。走行の記録（止まった場所）が少ないか、毎日違う場所に止めている可能性があります。</p>';
      } else {
        html += '<div class="tk-mtable-wrap"><table class="tk-mtable tk-ctable"><thead><tr><th>場所</th><th>住所</th><th>車両</th><th>地図</th></tr></thead><tbody>' +
          groups.map(function (g, i) {
            return '<tr' + (i === 0 ? ' class="is-target"' : '') + '><td>' + mark(i) + '</td><td class="tk-addr" data-g="' + i + '">住所を取得中…</td>' +
              '<td>' + g.devs.length + '台 ／ ' + devIds.length + '台</td>' +
              '<td><a href="' + mapUrl(g) + '" target="_blank" rel="noopener">地図で見る</a></td></tr>';
          }).join('') + '</tbody></table></div>';
        html += '<h3 class="tk-ch3">車両ごとの結果</h3><div class="tk-mtable-wrap"><table class="tk-mtable tk-ctable"><thead><tr><th>車両</th><th>止めている場所</th><th>その場所に止めた夜</th><th>センターからの距離</th></tr></thead><tbody>' +
          devIds.map(function (d) {
            var b = bases[d], i = gIdx[d];
            var dist = b ? distM(b, atC ? C : groups[0]) : null;
            var atC = C && current.bases && current.bases[d] && current.bases[d].fixed ? current.bases[d] : null;   // 決めたセンターに夜止めた日の数
            return '<tr><td>' + esc(nameOf[d] || d) + '</td>' +
              '<td>' + (b ? mark(i) : '<span class="tk-none">' + (drove[d] ? '見つかりません' : '期間中の走行なし') + '</span>') + '</td>' +
              '<td>' + (atC ? 'センターに ' + atC.nights + '夜 ／ ' + atC.days + '日' : b ? b.nights + '夜 ／ ' + b.days + '日' : '–') + '</td>' +
              '<td>' + (dist == null ? '–' : dist < 1000 ? Math.round(dist) + ' m' : (dist / 1000).toFixed(1) + ' km') + '</td></tr>';
          }).join('') + '</tbody></table></div>' +
          '<p class="tk-msub">「その場所に止めた夜」：調べた日のうち、1日の最後にその場所に止まった日の数です。「見つかりません」は、同じ場所に止めた夜が' + CONFIG.runs.minNights + '回未満の車両です。</p>';
      }
      chartRow = null;
      $('tk-modal-title').textContent = 'センター（拠点）の確認' + ($('tk-group').value ? '　' + ($('tk-group').selectedOptions[0].textContent || '').replace(/^[\s　]+/, '') : '');
      $('tk-modal-body').innerHTML = html;
      $('tk-modal').hidden = false;
      fitModal();
      $('tk-modal-close').focus();

      // 住所（MyGeotab の住所検索）。取れなければ緯度・経度を表示
      if (!groups.length) return;
      var coords = groups.map(function (g) { return { x: g.lon, y: g.lat }; });
      var put = function (list) {
        Array.prototype.forEach.call(document.querySelectorAll('#tk-modal-body .tk-addr'), function (td) {
          var g = groups[+td.dataset.g], a = list && list[+td.dataset.g];
          td.textContent = (g.fixed ? '（設定した位置。夜に止めている車両なし）' : '') +
            (a && a.formattedAddress ? a.formattedAddress : g.lat.toFixed(5) + ', ' + g.lon.toFixed(5));
        });
      };
      multiCall(api, [['GetAddresses', { coordinates: coords }]]).then(function (res) { put(res[0]); }, function () { put(null); });
    }

    var RULE_HINT = /ブレーキ|制動|加速|発進|速度|スピード|brak|accel|jackrabbit|speed/i;

    // ルール名の末尾が「 - 会社名」（例：急ブレーキ - 三井物産）のルールは、その会社専用とみなす。
    // 選んだグループ、またはその上の階層のグループ名に会社名が含まれる時だけ候補に出す
    var COMPANY_SUFFIX = /\s[-－–—]\s*([^-－–—]+)$/;
    function selectedGroupNames() {
      var gid = $('tk-group').value, names = [];
      if (!gid) return names;
      var parentOf = {};
      Object.keys(groupById).forEach(function (pid) {
        (groupById[pid].children || []).forEach(function (c) { parentOf[c.id] = pid; });
      });
      for (var id = gid, n = 0; id && groupById[id] && n < 20; id = parentOf[id], n++) {
        if (groupById[id].name) names.push(groupById[id].name);
      }
      return names;
    }
    function ruleFitsGroup(rule) {
      var m = COMPANY_SUFFIX.exec(rule.name || '');
      if (!m) return true;   // 会社名の付かないルールはどのグループでも表示
      var company = m[1].trim();
      return selectedGroupNames().some(function (n) { return n.indexOf(company) >= 0; });
    }

    function renderDiag() {
      var box = $('tk-diag');
      if (!current) { box.hidden = true; return; }
      var note = $('tk-diag-note');
      var allRules = (current.rules || []).slice().sort(function (a, b) {
        return String(a.name).localeCompare(String(b.name), 'ja');
      });
      var nameOf = {};
      allRules.forEach(function (r) { nameOf[r.id] = r.name; });
      var unit = $('tk-unit').value;
      var days = CONFIG.baselineDays + 1;

      // ルールが見つからない項目（＝設定の見直しが必要）
      var missing = current.diag.filter(function (d) {
        return d.ruleIds.some(function (x) { return !nameOf[x]; });
      });

      // ---- お知らせ（必要な時だけ、「判定に使うルール」欄の右側に短く表示）----
      var notes = [];
      if (missing.length) {
        notes.push('<p>⚠ <strong>「' + esc(missing.map(function (d) { return d.label; }).join('」「')) +
          '」のルールが見つかりません。</strong>左で選んでください</p>');
      }
      // 「ドライバー識別が不足」のお知らせは出さない（集計単位は上の「集計単位」で切り替えられるため）
      note.hidden = true;   // 以前の一覧上のお知らせ欄は使わない
      var noteHtml = notes.length ? '<div class="tk-rulebar-note">' + notes.join('') + '</div>' : '';

      // ---- 判定に使うルール（急ブレーキ・急加速・速度超過のプルダウン）----
      var ruleLabel = function (d) {
        var id = d.ruleIds[0];
        var catCfg = CONFIG.categories.filter(function (c) { return c.key === d.key; })[0];
        var def = catCfg.ruleIds;
        var autoIds = d.auto ? d.ruleIds : [];
        var list = allRules.filter(function (r) {
          if (d.overridden && r.id === id) return true;   // 選択中のルールは常に残す
          // 各プルダウンには、その項目のキーワードに合うルールだけを出す
          // モービルアイの項目には「ME…」のルールだけ、それ以外の項目には「ME…」以外のルールだけを出す（二重に数えないように）
          // Shield+ の項目には Shield+ のルール（PCW/PDZ L_REAR BACK など）だけを出し、ほかのモービルアイの項目には出さない
          if (catCfg.shieldOnly) return ruleFitsGroup(r) && CONFIG.shieldRule.test(r.name || '');
          if (CONFIG.shieldRule.test(r.name || '')) return false;
          return ruleFitsGroup(r) && (catCfg.hint || RULE_HINT).test(r.name || '') &&
            CONFIG.meRule.test(r.name || '') === (catCfg.group === 'me');
        });
        // 先頭の選択肢：標準ルール（急ブレーキ等）／自動で選んだルール（モービルアイ）
        var first = def.length
          ? '標準：' + def.map(function (x) { return nameOf[x] || x + '（見つかりません）'; }).join('、')
          : (autoIds.length ? '自動：' + autoNamesText(d.key, autoIds.map(function (x) { return nameOf[x] || x; })) : '（該当するルールなし）');
        var firstTip = def.length ? ruleTip(d.key, 'std', def.map(function (x) { return nameOf[x] || x; }).join('、'))
          : autoIds.length ? ruleTip(d.key, 'auto', autoNamesText(d.key, autoIds.map(function (x) { return nameOf[x] || x; }))) : '';
        var opts = '<option value=""' + (firstTip ? ' title="' + esc(firstTip) + '"' : '') + '>' + esc(first) + '</option>';
        if (d.overridden && !nameOf[id]) opts += '<option value="' + esc(id) + '" selected>' + esc(id) + '（見つかりません）</option>';
        var selTip = firstTip;
        opts += list.filter(function (r) { return def.indexOf(r.id) < 0; }).map(function (r) {
          var tip = ruleTip(d.key, NEW_RULE.test(r.name || '') ? 'new' : 'custom', r.name);
          if (d.overridden && r.id === id) selTip = tip;
          return '<option value="' + esc(r.id) + '"' + (d.overridden && r.id === id ? ' selected' : '') + ' title="' + esc(tip) + '">' + esc(r.name) + '</option>';
        }).join('');
        // プルダウンの下の件数（8日間 ◯件・ドライバー判明）は出さない（画面をすっきりさせるため）
        // マウスを乗せると、いま選んでいるルールの説明が出る（選択肢ごとの説明は、対応するブラウザーなら一覧を開いた時に出る）
        return '<label>' + esc(d.label) +
          '<select class="tk-rule tk-wide" data-key="' + d.key + '"' + (selTip ? ' title="' + esc(selTip) + '"' : '') + '>' + opts + '</select></label>';
      };
      // 列の見出しの定義に出す、項目ごとのルール名
      ruleNamesByKey = {};
      current.diag.forEach(function (d) { ruleNamesByKey[d.key] = d.ruleIds.map(function (x) { return nameOf[x] || x; }).join('・'); });
      applyHeaderDefs();
      // 上の段：標準（MyGeotab の標準ルール＝GOデバイスで検知）、下の段：自動（ルール名から自動で選ぶ＝カメラの警報）
      var isStd = function (d) { var cc = CONFIG.categories.filter(function (c) { return c.key === d.key; })[0]; return !!(cc && cc.ruleIds.length); };
      var mainDiag = current.diag.filter(function (d) { return d.group !== 'me'; });
      var mainHtml = mainDiag.filter(isStd).map(ruleLabel).join('');
      var autoHtml = mainDiag.filter(function (d) { return !isStd(d); }).map(ruleLabel).join('');
      // 連続運転時間（ルールの選択は不要。走行記録から計算）
      var D = CONFIG.drive;
      // 見た目はほかのルール（label＋プルダウン）とそろえる。詳しい条件はマウスを乗せると出る説明に
      // 基準はプルダウンで選ぶ（選んだものはこのブラウザに保存）
      var curPi = drivePresetIndex();
      var driveOpts = CONFIG.drivePresets.map(function (P, i) {
        return '<option value="' + i + '"' + (i === curPi ? ' selected' : '') + (P.note ? ' title="' + esc(P.note) + '"' : '') + '>' +
          esc(drivePresetLabel(P)) + '</option>';
      }).join('');
      if (curPi < 0) driveOpts = '<option value="" selected>' + esc(drivePresetLabel(D)) + '</option>' + driveOpts;
      mainHtml += '<label title="' + esc((CONFIG.drivePresets[curPi] && CONFIG.drivePresets[curPi].note ? CONFIG.drivePresets[curPi].note + '：' : '') + driveTxt('連続運転は{h}まで。{h}ごとに合計{brk}分以上の休憩が必要です（1回{unit}分以上の休憩は合算します。{unit}分未満の停車は休憩に数えません）')) + '">連続運転時間' +
        '<select id="tk-drive-preset" class="tk-wide">' + driveOpts + '</select></label>';
      var meDiag = current.diag.filter(function (d) { return d.group === 'me'; });
      var hasMe = CONFIG.categories.some(function (c) { return c.group === 'me'; });

      box.hidden = false;
      // 表示する項目のチェックボックス（外した項目は一覧・判定・グラフ・月次レポートに使わない）
      var pickHtml = '<div class="tk-rulebar-row tk-catpick"><div class="tk-rulebar-sub">表示する項目' +
        '<small>（外した項目は一覧・判定・グラフ・月次レポートに使いません）</small></div>' +
        mainCatCfgs().map(function (c) {
          return '<label class="tk-checkopt"><span><input type="checkbox" class="tk-catpick-cb" value="' + esc(c.key) + '"' +
            (hiddenCats[c.key] ? '' : ' checked') + '> ' + esc(c.label) + '</span></label>';
        }).join('') +
        // スコア減点の警報（衝突警告〜居眠りを1列にまとめた列）
        (current.hasScore ? '<label class="tk-checkopt"><span><input type="checkbox" class="tk-catpick-cb" value="sc"' +
          (hiddenCats.sc ? '' : ' checked') + '> スコア減点の警報</span></label>' : '') +
        '<span class="tk-catpick-btns"><button type="button" class="tk-btn tk-btn-sm" data-catpick="all">すべて選択</button>' +
        '<button type="button" class="tk-btn tk-btn-sm" data-catpick="none">すべて外す</button></span></div>';
      $('tk-diag-body').innerHTML = pickHtml +
        '<div class="tk-rulebar-row tk-rulebar-grp"><div class="tk-rulebar-sub" title="標準：MyGeotab にもとからある標準ルール（急ブレーキ・急加速・急旋回・速度超過・シートベルト・アイドリング）。GOデバイスの加速度センサー・GPS・車両の信号から記録します。連続運転時間は走行記録から計算します。">標準<small>GOデバイス（車載器）で検知する、MyGeotab の標準ルール。カメラがなくても記録されます</small></div>' +
        mainHtml + (autoHtml ? '' : noteHtml) + '</div>' +
        (autoHtml ? '<div class="tk-rulebar-row tk-rulebar-grp"><div class="tk-rulebar-sub" title="自動：カメラ（AI）が映像から検知し、MyGeotab にルールとして記録される警報（一時停止・車間距離不足・スマホ・喫煙など）。ルール名にキーワードが合うものを自動で選び、いくつかある時は合計します。プルダウンで1つに決めることもできます。">自動<small>カメラ（AI）が映像から検知する警報。ルール名から自動で選びます。カメラのない車両は0回です</small></div>' +
          autoHtml + noteHtml + '</div>' : '') +
        scRuleRowHtml() +
        // モービルアイの段。表示しない時も段は残し、右端のチェックで戻せるようにする
        (hasMe ? '<div class="tk-rulebar-row tk-rulebar-me"><div class="tk-rulebar-sub">モービルアイ</div>' +
          (showMe ? meDiag.map(ruleLabel).join('') : '<span class="tk-me-off">非表示中（一覧・判定・グラフに使いません）</span>') +
          '<label class="tk-checkopt tk-me-toggle"><span><input type="checkbox" id="tk-showme"' + (showMe ? ' checked' : '') + '> モービルアイを表示</span></label>' +
          '</div>' : '');
    }

    // 判定に使うルール：「安全スコアの減点」の段。スコア減点の警報の列に数えているルールを、種類ごとに表示する（選ぶことはできない）
    function scRuleRowHtml() {
      if (!current || !current.hasScore || hiddenCats.sc) return '';
      var byLabel = {};
      scoreRulesOf(current.rules || []).forEach(function (r) { (byLabel[r.label] = byLabel[r.label] || []).push(r.id); });
      var nameOf = {}; (current.rules || []).forEach(function (r) { nameOf[r.id] = r.name; });
      var boxes = CONFIG.score.cols.map(function (c) {
        var names = (byLabel[c.label] || []).map(function (id) { return nameOf[id] || id; });
        var txt = names.length ? '自動：' + names.join('＋') : '（該当するルールなし）';
        return '<div class="tk-sc-rule" title="' + esc(c.label + '：' + (names.length ? names.join('、') + ' を数えています（ルール名から自動で選びます）' : 'ルール名が合うルールがありません。0回のままです')) + '">' +
          esc(c.label) + '<span' + (names.length ? '' : ' class="none"') + '>' + esc(txt) + '</span></div>';
      }).join('');
      return '<div class="tk-rulebar-row tk-rulebar-grp"><div class="tk-rulebar-sub" title="安全スコアの減点：安全スコアを下げる警報のうち、一覧で別の列がないもの。衝突検知は車両の機器（GOデバイス）の加速度センサー、衝突警告・視線下向き・脇見・居眠りはカメラ（AI）が検知します。ルール名から自動で数えます。一覧の「スコア減点の警報」の列に出ます。">' +
        '安全スコアの減点<small>安全スコアを下げる警報（衝突検知は車両の機器の加速度センサー、ほかはカメラ）。ルール名から自動で数えます（選ぶことはできません）</small></div>' + boxes + '</div>';
    }

    function autoGrow(ta) {
      ta.style.height = 'auto';
      ta.style.height = (ta.scrollHeight + 2) + 'px';
    }

    function periodText(raw, unknownKm) {
      var t = 'ルール判定の対象期間　前日：' + md(raw.dayStart) +
        '　／　比較：' + md(raw.baseStart) + '〜' + md(addDays(raw.dayStart, -1)) + '（' + CONFIG.baselineDays + '日間）';
      if ($('tk-unit').value === 'driver' && unknownKm > 0) {
        t += '　／　ドライバー未識別の前日走行 ' + Math.round(unknownKm) + ' km は集計外';
      }
      return t;
    }

    function load() {
      if (loading || !api) return;
      loading = true;
      $('tk-reload').disabled = true;
      showMsg('データを取得しています…');
      var target = parseYmd($('tk-date').value);
      Promise.all([loadRaw(api, state, target, $('tk-group').value, categoriesFor($('tk-group').value)), getCenter(api)]).then(function (both) {
        var raw = both[0];
        raw.center = both[1];
        raw.centerOf = centerOfFor(raw.devices, raw.center);
        current = aggregate(raw, $('tk-unit').value);
        // 「センター戻り」の見出しの説明（マウスを乗せると出る）に、決めたセンターの住所を入れる
        applyHeaderDefs();

        current.unit = $('tk-unit').value;
        $('tk-period').textContent = periodText(raw, current.unknownKm);
        showMsg(current.rows.length ? '' : '前日に運行した対象がありません。日付・グループ・集計単位を確認してください。');
        populateFilters();
        render();
        renderDiag();
      }).catch(function (err) {
        current = null;
        $('tk-body').innerHTML = '';
        showMsg('データ取得に失敗しました：' + (err && err.message ? err.message : err), true);
      }).then(function () {
        loading = false;
        $('tk-reload').disabled = false;
      });
    }

    function rowFromEvent(ev) {
      var tr = ev.target.closest('tr[data-idx]');
      return tr && current ? { tr: tr, row: current.rows[+tr.dataset.idx] } : null;
    }

    function exportCsv() {
      if (!current) return;
      var head = ['対象', '車両（前日）', 'ドライバー（前日）', '前日走行km', CONFIG.baselineDays + '日計km'];
      // 「表示する項目」で外した項目は CSV にも出さない（モービルアイは今までどおり列を残す）
      var inData = {};
      (current.diag || []).forEach(function (d) { inData[d.key] = 1; });
      var csvCats = CONFIG.categories.filter(function (c) { return c.group === 'me' || inData[c.key]; });
      csvCats.forEach(function (c) {
        head.push(c.label + '(前日回数)', c.label + '(前日/100km)', c.label + '(平均/100km)');
      });
      head.push('最長の連続運転(分)', '連続運転の判定');
      head.push('安全スコア(前日)', '安全スコア(' + CONFIG.baselineDays + '日)', '燃費km/L(前日)', '燃費km/L(' + CONFIG.baselineDays + '日平均)');
      head.push('センター戻り(前日回数)', 'センター戻りの時刻', 'センター戻り(' + CONFIG.baselineDays + '日平均)', '輸送回数(前日)', '輸送回数(' + CONFIG.baselineDays + '日平均)');
      head.push('判定', '確認した変化', '点呼コメント', '確認済');
      var lines = [head];
      filteredRows().forEach(function (r) {
        var n = noteOf(r);
        var line = [labelOf(r).main, namesOf(r, 'device').join('、'), namesOf(r, 'driver').join('、'), Math.round(r.dayKm), Math.round(r.baseKm)];
        // 項目の列の並びをヘッダーと合わせる（表示しない項目は空欄）
        csvCats.forEach(function (cfg) {
          var c = r.cats.filter(function (x) { return x.key === cfg.key; })[0];
          if (c) line.push(c.day, fmt1(c.dayRate), fmt1(c.baseRate)); else line.push('', '', '');
        });
        line.push(r.drive ? Math.round(r.drive.maxMin) : '', r.drive ? (r.drive.exceeded ? '休憩不足' : 'OK') : '');
        var fx = function (v) { return v == null ? '' : v.toFixed(2); };
        line.push(r.score ? r.score.day : '', r.score && r.score.base != null ? r.score.base : '',
          r.fuel ? fx(r.fuel.day) : '', r.fuel ? fx(r.fuel.base) : '');
        var hm = function (t) { var d = new Date(t); return d.getHours() + ':' + pad(d.getMinutes()); };
        line.push(r.runs ? r.runs.back : '', r.runs ? r.runs.backAt.map(hm).join(' / ') : '', r.runs && r.runs.backBase != null ? r.runs.backBase.toFixed(1) : '');
        line.push(r.runs ? r.runs.day : '', r.runs && r.runs.base != null ? r.runs.base.toFixed(1) : '');
        line.push(STATUS[r.status].label, r.changes.map(function (c) { return c.text; }).join(' / '), n.comment, n.checked ? '済' : '');
        lines.push(line);
      });
      var csv = lines.map(function (l) {
        return l.map(function (v) { return '"' + String(v).replace(/"/g, '""') + '"'; }).join(',');
      }).join('\r\n');
      var blob = new Blob(['﻿' + csv], { type: 'text/csv;charset=utf-8' });
      var a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = '点呼一覧_' + $('tk-date').value + '.csv';
      document.body.appendChild(a);
      a.click();
      setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 0);
    }

    // ===== 月次レポート（画面とPDF） ======================================
    var monthly = null, mrLoading = false;
    var MR_NOTES_KEY = 'tenkoReport:mrNotes';
    var CAT_COLOR = { brake: '#2a78d6', accel: '#e0962b', corner: '#1aa39a', speed: '#7a5cc7', stop: '#d64545',
      tailgate: '#c2410c', belt: '#4d7c0f', phone: '#db2777', smoke: '#78716c', idle: '#0891b2', me: '#8aa0b8' };
    var num = function (v, d) { return v == null ? '–' : Number(v).toLocaleString('ja-JP', { minimumFractionDigits: d || 0, maximumFractionDigits: d || 0 }); };
    var ymdJ = function (d) { return d.getFullYear() + '/' + (d.getMonth() + 1) + '/' + d.getDate(); };

    function mrMsg(text, isErr) {
      var el = $('tk-mr-msg');
      el.hidden = !text; el.textContent = text || ''; el.className = 'tk-msg' + (isErr ? ' err' : '');
    }
    // 期間のプリセット：先月（1日〜末日）／今月（1日〜昨日）
    function mrPreset(kind) {
      var now = new Date(), y = now.getFullYear(), m = now.getMonth();
      var from = kind === 'this' ? new Date(y, m, 1) : new Date(y, m - 1, 1);
      var to = kind === 'this' ? addDays(new Date(y, m, now.getDate()), -1) : new Date(y, m, 0);
      if (to < from) to = from;
      $('tk-mr-from').value = ymd(from); $('tk-mr-to').value = ymd(to);
    }
    // 月次レポートを作った時の条件（グループ・集計単位・項目とルール・モービルアイの表示）。
    // 点呼一覧でこれらを変えてから開いた時に、前の条件のレポートを出したままにしないために使う
    function mrCondKey() {
      var gid = $('tk-group').value;
      return [gid, $('tk-unit').value, showMe ? 'me' : 'nome'].concat(categoriesFor(gid).map(function (c) {
        return c.key + ':' + c.ruleIds.join('+');
      })).join('|');
    }
    function openMonthly() {
      if (!$('tk-mr-from').value) mrPreset('last');
      $('tk-mr-notes').checked = store.get(MR_NOTES_KEY) === true;
      $('tenko').classList.add('mr-mode');
      window.scrollTo(0, 0);
      mrWhoFromMain = true;   // 対象は点呼一覧の車両・ドライバーの選択に合わせる
      // 前に作ったレポートの条件が今と違う時は、古いレポートを消して今の条件で作り直す
      if (monthly && monthly.condKey !== mrCondKey()) {
        monthly = null;
        $('tk-mr-out').innerHTML = '';
        $('tk-mr-pdf').disabled = true;
        makeMonthly();
      } else if (monthly) {
        // 条件が同じ時は取り直さず、対象だけ点呼一覧の選択に合わせて表示し直す
        mrMsg('');
        fillWho(monthly.unit || $('tk-unit').value);
        renderMonthly();
      }
    }
    function closeMonthly() { $('tenko').classList.remove('mr-mode'); }

    function makeMonthly() {
      if (mrLoading || !api) return;
      var f = $('tk-mr-from').value, t = $('tk-mr-to').value;
      if (!f || !t) { mrMsg('開始日と終了日を選んでください。', true); return; }
      var from = parseYmd(f), toExcl = addDays(parseYmd(t), 1);
      var nDays = Math.round((toExcl - from) / 86400000);
      if (nDays < 1) { mrMsg('終了日は開始日より後の日付にしてください。', true); return; }
      if (nDays > CONFIG.monthly.maxDays) { mrMsg('期間は' + CONFIG.monthly.maxDays + '日以内にしてください（今は' + nDays + '日）。', true); return; }
      // 比較する前の期間：1日〜末日のちょうど1か月なら前の月、それ以外は同じ日数だけ前
      var fullMonth = from.getDate() === 1 && toExcl.getDate() === 1 && (toExcl.getMonth() - from.getMonth() + 12) % 12 === 1;
      var prevFrom = fullMonth ? new Date(from.getFullYear(), from.getMonth() - 1, 1) : addDays(from, -nDays);
      var gid = $('tk-group').value, unit = $('tk-unit').value, condKey = mrCondKey();
      var opt0 = $('tk-group').selectedOptions[0];
      var groupName = gid && opt0 ? opt0.textContent.replace(/^[\s　]+/, '') : 'すべて';
      mrLoading = true;
      $('tk-mr-make').disabled = true; $('tk-mr-pdf').disabled = true;
      $('tk-mr-out').innerHTML = '';
      Promise.all([loadMonthly(api, state, { from: from, toExcl: toExcl, prevFrom: prevFrom, groupId: gid, cats: categoriesFor(gid) }, function (s) { mrMsg(s); }), getCenter(api)])
        .then(function (both) {
          var raw = both[0];
          raw.center = both[1];
          raw.centerOf = centerOfFor(raw.devices, raw.center);
          monthly = aggregateMonthly(raw, unit, { from: from, toExcl: toExcl, prevFrom: prevFrom });
          monthly.fullMonth = fullMonth;
          // グループ名は「作成」を押した時のもの（読み込み中にグループを変えても、データと名前がずれないように）
          monthly.groupName = groupName;
          monthly.condKey = condKey;
          monthly.withNotes = $('tk-mr-notes').checked;
          mrMsg(monthly.rows.length ? '' : 'この期間に運行した対象がありません。期間・グループ・集計単位を確認してください。');
          fillWho(unit);
          renderMonthly();
          $('tk-mr-pdf').disabled = !monthly.rows.length;
        }).catch(function (err) {
          monthly = null;
          mrMsg('データ取得に失敗しました：' + (err && err.message ? err.message : err), true);
        }).then(function () { mrLoading = false; $('tk-mr-make').disabled = false; });
    }

    // 「対象」のプルダウン：全体＋期間内に運行した車両（ドライバー）。
    // 点呼一覧から開いた時（mrWhoFromMain）は、点呼一覧の車両・ドライバーの選択を使う（「すべて」なら全体）。
    // 月次レポートの画面の中で作り直した時は、そこで選んでいた対象を残す
    var mrWhoFromMain = true;
    function mainWho(unit) { return unit === 'driver' ? $('tk-fdrv').value : $('tk-fdev').value; }
    function fillWho(unit) {
      var sel = $('tk-mr-who'), keep = sel.value;
      var rows = monthly.rows.slice().sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'ja'); });
      sel.innerHTML = '<option value="">全体（' + rows.length + (unit === 'driver' ? '人' : '台') + '）</option>' +
        rows.map(function (r) { return '<option value="' + esc(r.id) + '">' + esc(r.name) + '</option>'; }).join('');
      var has = function (id) { return id && rows.some(function (r) { return r.id === id; }); };
      var fromMain = mrWhoFromMain, want = fromMain ? mainWho(unit) : keep;
      sel.value = has(want) ? want : '';
      sel.disabled = !rows.length;
      mrWhoFromMain = false;
      if (fromMain) mrWhoNote(unit, want && !has(want));   // お知らせは点呼一覧から開いた時だけ
    }
    // 点呼一覧で選んだものが月次レポートの対象にできない時のお知らせ
    function mrWhoNote(unit, notFound) {
      var msg = '';
      if (unit !== 'driver' && !$('tk-fdev').value && $('tk-fdrv').value) {
        msg = '点呼一覧でドライバーを選んでいますが、集計単位が「車両」のため全体を表示しています。ドライバーのレポートは、点呼一覧の集計単位を「ドライバー」にしてから作成してください。';
      } else if (notFound) {
        msg = '点呼一覧で選んだ' + (unit === 'driver' ? 'ドライバー' : '車両') + 'は、この期間に運行していないため、全体を表示しています。';
      }
      if (msg) mrMsg(msg);
    }
    // 1人（1台）を選んだ時の見せ方：全体の数字の代わりに、その対象の数字を使う
    function personView(base, e) {
      var v = {};
      Object.keys(base).forEach(function (k) { v[k] = base[k]; });
      v.rows = [e];
      v.person = e;
      v.fleet = { km: e.km, prevKm: e.prevKm, kmByDay: e.kmByDay, c: e.c, pts: e.pts,
        score: e.score, prevScore: e.prevScore, driveOverDays: e.driveOverDays, kpl: e.kpl,
        hasRuns: !!e.hasRuns, runs: e.runs, runDays2: e.runDays2, runDays1: e.runDays1,
        scoreByDay: e.kmByDay.map(function (km, i) { return base.hasScore && km > 0 ? scoreOf(e.pts.byDay[i], km) : null; }) };
      return v;
    }
    // 月次レポートの一覧：スコア減点の警報（衝突警告〜居眠り）のうち、あったものだけを「脇見 10・視線下向き 1」のように並べる
    function mrScText(r) {
      var list = CONFIG.score.cols.filter(function (c) { return (r.crit || {})[c.label] > 0; })
        .map(function (c) { return esc(c.short || c.label) + ' ' + r.crit[c.label]; });
      return list.length ? list.join('・') : '<span class="mr-none">0</span>';
    }
    // 個人のレポート：日ごとの表
    function mrDailyHtml(m) {
      var e = m.person, mainCats = m.cats.filter(function (c) { return c.group !== 'me'; }), meCats = m.cats.filter(function (c) { return c.group === 'me'; });
      var rowsHtml = '', R = !!e.hasRuns;
      for (var i = 0; i < m.nDays; i++) {
        var day = addDays(m.from, i), km = e.kmByDay[i], d = e.driveByDay[i], sc = m.fleet.scoreByDay[i];
        var lbl = '<td class="l">' + md(day) + '（' + WEEK[day.getDay()] + '）</td>';
        if (!(km > 0)) { rowsHtml += '<tr class="mr-off">' + lbl + (R ? '<td>0</td>' : '') + '<td colspan="' + (3 + mainCats.length + (meCats.length ? 1 : 0) + (m.hasScore ? 2 : 0)) + '" class="l">運行なし</td></tr>'; continue; }
        lbl += R ? '<td><b>' + e.runsByDay[i] + '</b></td>' : '';
        // スコアが下がった原因：その日の危険度の高い警報の種類と回数（多い順）
        var cb = e.critByDay[i];
        var cause = Object.keys(cb).sort(function (a, b) { return cb[b] - cb[a]; }).map(function (k) { return k + ' ' + cb[k] + '回'; }).join('・');
        rowsHtml += '<tr' + (sc != null && sc < CONFIG.score.okScore ? ' class="mr-low"' : '') + '>' + lbl + '<td>' + (km < 1 ? '1未満' : num(km)) + '</td>' +
          mainCats.map(function (c) { var n = e.c[c.key].byDay[i]; return '<td' + (n ? ' class="hit"' : '') + '>' + n + '</td>'; }).join('') +
          (meCats.length ? '<td>' + meCats.reduce(function (a, c) { return a + e.c[c.key].byDay[i]; }, 0) + '</td>' : '') +
          (m.hasScore ? '<td><b class="' + scoreCls(sc) + '">' + (sc == null ? '–' : sc) + '</b></td>' +
            '<td class="l mr-cause' + (sc != null && sc < CONFIG.score.okScore ? ' bad' : '') + '">' + (cause || '<span class="mr-none">—</span>') + '</td>' : '') +
          '<td' + (d && d.exceeded ? ' class="bad"' : '') + '>' + (d ? fmtDur(d.maxMin) + (d.exceeded ? '（休憩不足）' : '') : '–') + '</td>' +
          '<td>' + (d ? fmtDur(d.driveMin) : '–') + '</td></tr>';
      }
      // 合計の行（運行日数・距離・回数の合計、期間の安全スコア、警報の内訳、最長の連続運転、運転時間の合計）
      var driveTotal = 0, maxCont = 0;
      e.driveByDay.forEach(function (d) { if (d) { driveTotal += d.driveMin; if (d.maxMin > maxCont) maxCont = d.maxMin; } });
      var critAll = Object.keys(e.crit).sort(function (a, b) { return e.crit[b] - e.crit[a]; }).map(function (k) { return k + ' ' + e.crit[k] + '回'; }).join('・');
      var foot = '<tr><td class="l">合計（運行 ' + e.activeDays + '日）</td>' +
        (R ? '<td>' + e.runs + '<div class="mr-sub">2回の日 ' + e.runDays2 + '・1回の日 ' + e.runDays1 + '</div></td>' : '') +
        '<td>' + num(e.km) + '</td>' +
        mainCats.map(function (c) { return '<td>' + e.c[c.key].cur + '</td>'; }).join('') +
        (meCats.length ? '<td>' + meCats.reduce(function (a, c) { return a + e.c[c.key].cur; }, 0) + '</td>' : '') +
        (m.hasScore ? '<td><b class="' + scoreCls(e.score) + '">' + (e.score == null ? '–' : e.score) + '</b></td>' +
          '<td class="l mr-cause">' + (critAll || '<span class="mr-none">—</span>') + (e.lowDays ? '<div class="mr-sub">' + CONFIG.score.okScore + '点未満の日 ' + e.lowDays + '日</div>' : '') + '</td>' : '') +
        '<td' + (e.driveOverDays ? ' class="bad"' : '') + '>' + (maxCont ? fmtDur(maxCont) : '–') + (e.driveOverDays ? '<div class="mr-sub">休憩不足 ' + e.driveOverDays + '日</div>' : '') + '</td>' +
        '<td>' + (driveTotal ? fmtDur(driveTotal) : '–') + '</td></tr>';
      return '<section class="mr-sec"><h2>日ごとの記録</h2><div class="mr-scroll"><table class="mr-table mr-num mr-wide"><thead><tr><th class="l">日付</th>' +
        (R ? '<th>輸送回数<br><small>回</small></th>' : '') + '<th>走行<br>距離<br><small>km</small></th>' +
        mainCats.map(function (c) { return '<th>' + mrHead(c) + '<br><small>回</small></th>'; }).join('') +
        (meCats.length ? '<th>モービル<br>アイ<br><small>回</small></th>' : '') +
        (m.hasScore ? '<th>安全<br>スコア<br><small>点</small></th><th class="l">スコアが下がった原因<br><small>スコアを下げた警報</small></th>' : '') +
        '<th>最長の<br>連続運転</th><th>運転時間<br><small>合計</small></th></tr></thead><tbody>' + rowsHtml + '</tbody>' +
        '<tfoot class="mr-total">' + foot + '</tfoot></table></div>' +
        '<p class="mr-note">合計の行の安全スコアは、期間全体の距離と警報で計算した点数です（日ごとの点数の平均ではありません）。</p></section>';
    }

    // 比較する期間の呼び方（1日〜末日のちょうど1か月なら「前月の期間」）。renderMonthly で設定
    var prevWord = '前の期間';
    // 前の期間との差（矢印）。worseUp：増えると悪い項目
    function diffHtml(cur, prev, digits, worseUp, unitText) {
      if (cur == null || prev == null) return '<span class="mr-diff">' + prevWord + ' –</span>';
      var d = cur - prev, eps = Math.pow(10, -(digits || 0)) / 2;
      var cls = Math.abs(d) < eps ? '' : (d > 0) === worseUp ? ' bad' : ' good';
      var arrow = Math.abs(d) < eps ? '→' : d > 0 ? '▲' : '▼';
      return '<span class="mr-diff' + cls + '">' + prevWord + ' ' + num(prev, digits) + (unitText || '') + ' ' + arrow + '</span>';
    }
    function rate(n, km) { return km > 0 ? n / km * 100 : null; }

    // 日別の警報件数（積み上げ棒）
    function mrStackChart(m) {
      var W = 1000, H = 210, ml = 36, mr = 10, mt = 14, mb = 30, n = m.nDays;
      var series = m.cats.filter(function (c) { return c.group !== 'me'; }).map(function (c) {
        return { label: c.label, color: CAT_COLOR[c.key] || '#888', v: m.fleet.c[c.key].byDay };
      });
      var meCats = m.cats.filter(function (c) { return c.group === 'me'; });
      if (meCats.length) {
        series.push({ label: 'モービルアイ', color: CAT_COLOR.me, v: m.fleet.kmByDay.map(function (x, i) {
          return meCats.reduce(function (a, c) { return a + m.fleet.c[c.key].byDay[i]; }, 0);
        }) });
      }
      var tot = []; for (var i = 0; i < n; i++) tot.push(series.reduce(function (a, s) { return a + s.v[i]; }, 0));
      var sc = niceScale(Math.max.apply(null, tot.concat([0])), true);
      var pw = W - ml - mr, ph = H - mt - mb, band = pw / n, bw = Math.max(4, band * 0.68);
      var Y = function (v) { return mt + ph - v / sc.max * ph; };
      var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" class="mr-chart" role="img" aria-label="日別の警報件数">';
      for (var t = 0; t <= sc.max + 1e-9; t += sc.step) {
        s += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + Y(t) + '" y2="' + Y(t) + '" stroke="' + (t === 0 ? CHART.axis : CHART.grid) + '"/>' +
          '<text x="' + (ml - 6) + '" y="' + (Y(t) + 3.5) + '" text-anchor="end" font-size="11" fill="' + CHART.muted + '">' + t + '</text>';
      }
      // マウスを乗せた時の吹き出し用に、日ごとの件数を残しておく
      mrStackData = { from: m.from, series: series };
      for (var d = 0; d < n; d++) {
        var x = ml + d * band + (band - bw) / 2, base = 0, day = addDays(m.from, d), wd = day.getDay();
        // その日の列全体（透明）：棒の上や細い部分にマウスがあっても、その日の内訳を出す
        s += '<rect class="mr-hit" data-d="' + d + '" x="' + (ml + d * band) + '" y="' + mt + '" width="' + band + '" height="' + ph + '" fill="transparent"/>';
        series.forEach(function (sr, si) {
          var v = sr.v[d]; if (!v) return;
          s += '<rect class="mr-hit mr-seg" data-d="' + d + '" data-s="' + si + '" x="' + x + '" y="' + Y(base + v) + '" width="' + bw + '" height="' + (Y(base) - Y(base + v)) + '" fill="' + sr.color + '"/>';
          base += v;
        });
        s += '<text x="' + (ml + d * band + band / 2) + '" y="' + (H - mb + 14) + '" text-anchor="middle" font-size="10" fill="' + (wd === 0 ? '#c53030' : wd === 6 ? '#2b6cb0' : CHART.muted) + '">' + day.getDate() + '</text>';
      }
      s += '</svg>';
      var legend = '<div class="mr-legend">' + series.map(function (sr) { return '<span><i style="background:' + sr.color + '"></i>' + esc(sr.label) + '</span>'; }).join('') + '</div>';
      return legend + s;
    }
    // 日別の警報件数のグラフにマウスを乗せた時の吹き出し：乗せた色の警報と件数（太字）＋その日の内訳（多い順）
    var mrStackData = null;
    // 月次レポートの表の見出し：単語の途中で折り返さないよう、改行する位置を決めておく（「|」で改行）
    var MR_HEAD = { brake: '急ブレ|ーキ', speed: '速度|超過', stop: '一時停止|無視', tailgate: '車間距離|不足', belt: 'シートベルト' };
    // MR_HEAD_LEFT：2行の見出しを左でそろえる項目（例：「急ブレ／ーキ」を文章の折り返しと同じ形にする）
    var MR_HEAD_LEFT = { brake: 1 };
    function mrHead(c) {
      var h = (MR_HEAD[c.key] || c.label).split('|').map(esc).join('<br>');
      return MR_HEAD_LEFT[c.key] ? '<span class="mr-hd-l">' + h + '</span>' : h;
    }
    function mrStackTipHtml(d, si) {
      var sd = mrStackData; if (!sd) return '';
      var day = addDays(sd.from, d), total = 0;
      var items = sd.series.map(function (sr, i) { total += sr.v[d]; return { i: i, label: sr.label, color: sr.color, v: sr.v[d] }; })
        .filter(function (it) { return it.v > 0; }).sort(function (a, b) { return b.v - a.v; });
      var h = '';
      if (si != null && sd.series[si]) h += '<div class="mr-tip-main"><i style="background:' + sd.series[si].color + '"></i>' + esc(sd.series[si].label) + '　' + sd.series[si].v[d] + '件</div>';
      h += '<div class="mr-tip-day">' + (day.getMonth() + 1) + '/' + day.getDate() + '（' + WEEK[day.getDay()] + '）　合計 ' + total + '件</div>';
      h += items.length ? items.map(function (it) {
        return '<div class="mr-tip-row' + (it.i === si ? ' on' : '') + '"><i style="background:' + it.color + '"></i><span>' + esc(it.label) + '</span><b>' + it.v + '</b></div>';
      }).join('') : '<div class="mr-tip-row">警報なし</div>';
      return h;
    }

    // 日別の安全スコア（折れ線。80点・60点の線つき）
    function mrScoreChart(m) {
      var W = 1000, H = 190, ml = 36, mr = 10, mt = 12, mb = 30, n = m.nDays, S = CONFIG.score;
      var pw = W - ml - mr, ph = H - mt - mb, band = pw / n;
      var Y = function (v) { return mt + ph - v / 100 * ph; }, X = function (i) { return ml + i * band + band / 2; };
      var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" class="mr-chart" role="img" aria-label="日別の安全スコア">';
      [0, 20, 40, 60, 80, 100].forEach(function (t) {
        var ref = t === S.okScore || t === S.lowScore;
        s += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + Y(t) + '" y2="' + Y(t) + '" stroke="' + (ref ? (t === S.okScore ? '#16794a' : '#b45309') : t === 0 ? CHART.axis : CHART.grid) + '"' + (ref ? ' stroke-dasharray="5 4"' : '') + '/>' +
          '<text x="' + (ml - 6) + '" y="' + (Y(t) + 3.5) + '" text-anchor="end" font-size="11" fill="' + CHART.muted + '">' + t + '</text>';
      });
      var seg = [], segs = [];
      m.fleet.scoreByDay.forEach(function (v, i) {
        if (v == null) { if (seg.length) segs.push(seg); seg = []; return; }
        seg.push(X(i) + ',' + Y(v));
      });
      if (seg.length) segs.push(seg);
      segs.forEach(function (sg) { s += '<polyline points="' + sg.join(' ') + '" fill="none" stroke="#2a78d6" stroke-width="2.5" stroke-linejoin="round"/>'; });
      m.fleet.scoreByDay.forEach(function (v, i) {
        var day = addDays(m.from, i), wd = day.getDay();
        if (v != null) s += '<circle cx="' + X(i) + '" cy="' + Y(v) + '" r="3.5" fill="#fff" stroke="' + (v < S.lowScore ? '#c53030' : v < S.okScore ? '#b45309' : '#2a78d6') + '" stroke-width="2"/>';
        s += '<text x="' + X(i) + '" y="' + (H - mb + 14) + '" text-anchor="middle" font-size="10" fill="' + (wd === 0 ? '#c53030' : wd === 6 ? '#2b6cb0' : CHART.muted) + '">' + day.getDate() + '</text>';
      });
      return s + '</svg>';
    }

    // 点呼の確認記録（このブラウザに保存した「確認」と編集したコメント）
    function mrNotesHtml(m) {
      // 縦に長くならないよう、運行日の「1〜10日」「11〜20日」「21日〜月末」ごとに表を分けて横に並べる
      var rowsHtml = '', total = 0, checked = 0, comments = [], chunks = [], chunkKey = null;
      var flush = function () { if (chunkKey != null) chunks.push({ title: chunkKey.title, rows: rowsHtml }); rowsHtml = ''; };
      for (var i = 0; i < m.nDays; i++) {
        var dd = addDays(m.from, i), part = Math.min(2, Math.floor((dd.getDate() - 1) / 10)), ck = dd.getFullYear() + '-' + dd.getMonth() + '-' + part;
        if (!chunkKey || chunkKey.id !== ck) {
          flush();
          chunkKey = { id: ck, title: (dd.getMonth() + 1) + '/' + (part * 10 + 1) + '〜' + (part < 2 ? (part + 1) * 10 : '末') };
        }
        var day = addDays(m.from, i), key = ymd(day), ran = 0, ok = 0;
        m.rows.forEach(function (r) {
          if (!(r.kmByDay[i] > 0)) return;
          ran++;
          var saved = store.get('tenkoReport:' + key + ':' + m.unit + ':' + r.id) || {};
          if (saved.checked) ok++;
          if (typeof saved.comment === 'string' && saved.comment.trim()) comments.push({ day: day, name: r.name, text: saved.comment });
        });
        total += ran; checked += ok;
        if (ran) rowsHtml += '<tr><td>' + md(day) + '（' + WEEK[day.getDay()] + '）</td><td>' + ran + '</td><td>' + ok + '</td><td>' + (ran ? Math.round(ok / ran * 100) + '%' : '–') + '</td></tr>';
      }
      flush();
      var tablesHtml = '<div class="mr-notes-cols">' + chunks.map(function (c) {
        return '<div class="mr-notes-col"><div class="mr-notes-title">' + esc(c.title) + '</div>' +
          '<table class="mr-table mr-notes-tbl"><thead><tr><th>運行日</th><th>点呼対象</th><th>確認済</th><th>確認率</th></tr></thead><tbody>' +
          (c.rows || '<tr><td colspan="4" class="mr-none">運行なし</td></tr>') + '</tbody></table></div>';
      }).join('') + '</div>';
      // 点呼は運行日の翌朝に行うため、「運行日」の記録として数える
      var html = '<section class="mr-sec"><h2>点呼の確認記録</h2>' +
        '<p class="mr-note">運行日ごとに、ドライバー安全レポートで「確認」にチェックした数です。<b>このパソコンのブラウザに保存した記録だけ</b>が対象です（別のパソコンで確認した分は入りません）。</p>' +
        '<p class="mr-kv">確認済　<b>' + checked + '</b> ／ ' + total + '件（' + (total ? Math.round(checked / total * 100) : 0) + '%）</p>' +
        tablesHtml;
      if (comments.length) {
        html += '<h3>編集した点呼コメント</h3><table class="mr-table"><thead><tr><th>運行日</th><th>' + (m.unit === 'driver' ? 'ドライバー' : '車両') + '</th><th>コメント</th></tr></thead><tbody>' +
          comments.map(function (c) { return '<tr><td>' + md(c.day) + '</td><td>' + esc(c.name) + '</td><td class="mr-wrap">' + esc(c.text) + '</td></tr>'; }).join('') + '</tbody></table>';
      }
      return html + '</section>';
    }

    // ===== 運転手教育用レポート（A4縦・1人1枚） =====
    var MR_STYLE_KEY = 'tenkoReport:mrStyle';
    function isEdu() { return $('tk-mr-style').value === 'edu'; }
    var jDate = function (d) { return d.getFullYear() + '年' + (d.getMonth() + 1) + '月' + d.getDate() + '日'; };
    function fmtSec(sec) {
      var s = Math.round(sec), h = Math.floor(s / 3600), mi = Math.floor(s % 3600 / 60), ss = s % 60;
      if (h) return h + '時間' + (mi ? mi + '分' : '');
      if (mi) return mi + '分' + (ss && mi < 10 ? ss + '秒' : '');
      return ss + '秒';
    }
    var signed = function (v, d) { var a = Math.abs(v) < Math.pow(10, -(d || 0)) / 2; return a ? '±0' : (v > 0 ? '+' : '−') + num(Math.abs(v), d); };
    // 所属：車両・ドライバーが入っているグループ（システムのグループは除く）
    function eduGroupNames(m, e) {
      var list = [];
      if (m.unit === 'device') {
        var dv = (m.devices || []).filter(function (d) { return d.id === e.id; })[0];
        list = dv && dv.groups || [];
      } else {
        var u = (m.users || []).filter(function (x) { return x.id === e.id; })[0];
        list = u ? (u.companyGroups || []).concat(u.driverGroups || []) : [];
      }
      var seen = {}, names = list.map(function (g) { return g && g.id; }).filter(function (id) {
        if (!id || SYSTEM_GROUP.test(id) || seen[id]) return false;
        return (seen[id] = 1);
      }).map(function (id) { return groupById[id] && groupById[id].name; }).filter(Boolean);
      if (!names.length && m.groupName && m.groupName !== 'すべて') names = [m.groupName];
      return names.slice(0, 2).join('・') || '—';
    }
    // 評価結果の表の1行分のデータ
    function eduItems(m, e) {
      var E = CONFIG.edu, items = [], hasPrev = e.prevKm > 0;
      var catBy = {}; m.cats.forEach(function (c) { catBy[c.key] = c; });
      var meCats = m.cats.filter(function (c) { return c.group === 'me'; });
      E.rows.forEach(function (key) {
        var I = E.items[key] || {}, it = { key: key, label: I.label, metric: driveTxt(I.metric), weight: I.weight || 0, unit: '件', digits: 0, hasPrev: hasPrev };
        if (key === 'fuel') {
          if (e.kpl == null && e.prevKpl == null) return;
          it.unit = 'km/L'; it.digits = 2; it.higherBetter = true; it.cur = e.kpl; it.prev = e.prevKpl; it.hasPrev = e.prevKpl != null;
        } else if (key === 'drive') {
          it.unit = '日'; it.cur = e.driveOverDays; it.prev = e.prevDriveOverDays;
          if (e.maxCont) it.curSub = '最長 ' + fmtDur(e.maxCont);
        } else if (key === 'me') {
          if (!meCats.length) return;
          it.cur = meCats.reduce(function (a, c) { return a + e.c[c.key].cur; }, 0);
          it.prev = meCats.reduce(function (a, c) { return a + e.c[c.key].prev; }, 0);
        } else {
          var c = catBy[key];
          if (!c || c.group === 'me' || !e.c[key]) return;
          var cc = e.c[key];
          it.label = it.label || c.label;
          if (key === 'idle' && (cc.secN.cur || cc.secN.prev)) {   // アイドリングは時間（分）で比べる
            it.unit = '分'; it.cur = Math.round(cc.sec.cur / 60); it.prev = Math.round(cc.sec.prev / 60);
            var ratio = function (min, dm) { return dm > 0 ? '（' + (min / dm * 100).toFixed(1) + '%）' : ''; };
            it.curSub = ratio(cc.sec.cur / 60, e.driveMin.cur); it.prevSub = ratio(cc.sec.prev / 60, e.driveMin.prev);
          } else {
            it.cur = cc.cur; it.prev = cc.prev;
            if (/^(brake|accel|corner|tailgate)$/.test(key)) {
              it.curSub = '（' + num(rate(cc.cur, e.km), 2) + ' 件/100km）';
              it.prevSub = '（' + num(rate(cc.prev, e.prevKm), 2) + ' 件/100km）';
            } else if (cc.secN.cur || cc.secN.prev) {
              if (cc.secN.cur) it.curSub = '（計 ' + fmtSec(cc.sec.cur) + '）';
              if (cc.secN.prev) it.prevSub = '（計 ' + fmtSec(cc.sec.prev) + '）';
            }
          }
        }
        it.label = it.label || key;
        // 判定：0件＝良好、減った＝改善、増えた＝注意、同じ＝変化なし（燃費は上がると改善）
        var cur = it.cur, prev = it.hasPrev ? it.prev : null, eps = Math.pow(10, -it.digits) / 2;
        if (cur == null) it.status = null;
        // 燃費は1%未満の差なら「変化なし」（記録の誤差程度のため）
        else if (key === 'fuel') it.status = prev == null ? null : cur > prev * 1.01 ? 'better' : cur < prev * 0.99 ? 'warn' : 'flat';
        else if (cur === 0) it.status = 'good';
        else if (prev == null) it.status = null;
        else it.status = cur < prev ? 'better' : cur > prev ? 'warn' : 'flat';
        if (cur != null && prev != null) { it.diff = cur - prev; it.pct = prev > 0 ? (cur / prev - 1) * 100 : null; }
        items.push(it);
      });
      return items;
    }
    // 車両番号・所属名が長い時は、1行（せいぜい2行）に収まるよう文字を小さくする（欄の幅は約40mm＝約150px）
    function fitSize(text, max) {
      var w = 0;
      String(text || '').split('').forEach(function (ch) { w += /[\x20-\x7e]/.test(ch) ? 0.62 : 1; });   // 半角は全角の約0.6
      var px = Math.max(11, Math.min(max, Math.floor(125 / Math.max(w, 1))));
      return px < max ? ' style="font-size:' + px + 'px"' : '';
    }
    var EDU_BADGE = { better: ['改善', 'ed-b-better'], good: ['良好', 'ed-b-good'], warn: ['注意', 'ed-b-warn'], flat: ['変化なし', 'ed-b-flat'] };
    function eduSheetHtml(m, e) {
      var E = CONFIG.edu, S = CONFIG.score, isDev = m.unit === 'device', pw = m.fullMonth ? '前月' : '前期間';
      var last = addDays(m.toExcl, -1), prevLast = addDays(m.from, -1), now = new Date();
      var items = eduItems(m, e), byKey = {};
      items.forEach(function (it) { byKey[it.key] = it; });
      var fuel = byKey.fuel;

      // ---- ヘッダー ----
      var h = '<article class="ed-sheet">' +
        '<header class="ed-head"><div class="ed-head-l">' + (E.company ? '<div class="ed-brand">' + esc(E.company) + '</div>' : '') +
        '<h1>安全運転レポート</h1><p>安全運転と燃費の状況を振り返り、次月の改善につなげます。</p></div>' +
        '<div class="ed-period"><div>対象期間：</div><div>' + jDate(m.from) + ' 〜 ' + jDate(last) + '</div>' +
        '<div class="ed-sm">比較：' + pw + '（' + md(m.prevFrom) + '〜' + md(prevLast) + '）</div><div>発行日：' + jDate(now) + '</div></div></header>';

      // ---- 概要（ドライバー・所属・スコア・距離・日数・燃費） ----
      var subNames = isDev ? Object.keys(e.drvs).map(function (id) { return m.userName[id] || id; }) : Object.keys(e.devs).map(function (id) { return m.devName[id] || id; });
      var delta = function (cur, prev, d, pct) {
        if (cur == null || prev == null) return '';
        var v = pct ? (prev > 0 ? (cur / prev - 1) * 100 : null) : cur - prev;
        if (v == null) return '';
        var z = Math.abs(v) < Math.pow(10, -(d || 0)) / 2;
        return '<span class="ed-delta ' + (z ? '' : v > 0 ? 'up' : 'down') + '">' + (z ? '→ ' : v > 0 ? '▲ ' : '▼ ') + signed(v, d) + (pct ? '%' : '') + '</span>';
      };
      h += '<section class="ed-summary"><div class="ed-who"><div><span>' + (isDev ? '車両' : 'ドライバー') + '</span><strong' + fitSize(e.name, 19) + '>' + esc(e.name) + '</strong>' +
        (subNames.length ? '<small>' + (isDev ? '運転者：' : '使用車両：') + esc(subNames.slice(0, 3).join('、') + (subNames.length > 3 ? ' ほか' : '')) + '</small>' : '') + '</div>' +
        '<div><span>所属</span><strong class="ed-org"' + fitSize(eduGroupNames(m, e), 15) + '>' + esc(eduGroupNames(m, e)) + '</strong></div></div>' +
        '<div class="ed-kpis">' +
        '<div><span>安全運転スコア</span><strong><b class="' + scoreCls(e.score) + '">' + (e.score == null ? '–' : e.score) + '</b><small>/100</small></strong>' + delta(e.score, e.prevScore, 0) + '</div>' +
        '<div><span>走行距離</span><strong>' + num(e.km) + '<small>km</small></strong></div>' +
        '<div><span>運転日数</span><strong>' + e.activeDays + '<small>日</small></strong></div>' +
        '<div><span>平均燃費</span><strong>' + (e.kpl == null ? '–' : e.kpl.toFixed(2)) + '<small>km/L</small></strong>' + delta(e.kpl, e.prevKpl, 1, true) + '</div>' +
        '</div></section>';

      // ---- 評価結果（前月比） ----
      var val = function (v, it) { return v == null ? '–' : num(v, it.digits) + ' <small>' + it.unit + '</small>'; };
      h += '<section class="ed-sec"><h2><i class="ed-ico ed-ico-bar"></i>評価結果<small>（' + pw + '比）</small></h2>' +
        // 列の幅を決めておき、表が用紙の幅より広くならないようにする（入りきらない時は補足だけ下の行に回る）
        '<table class="ed-table"><colgroup><col style="width:17%"><col style="width:18%"><col style="width:19.5%"><col style="width:19.5%"><col style="width:16%"><col style="width:10%"></colgroup>' +
        '<thead><tr><th>評価項目</th><th>評価指標</th><th>当月実績</th><th>' + pw + '実績</th><th>増減</th><th>評価</th></tr></thead><tbody>' +
        items.map(function (it) {
          var b = EDU_BADGE[it.status];
          var diff = it.diff == null ? '–' : signed(it.diff, it.digits) + ' ' + it.unit +
            (it.key === 'fuel' ? (it.pct == null ? '' : '（' + signed(it.pct, 1) + '%）') : '（' + (it.pct == null ? '–' : signed(it.pct, 0) + '%') + '）');
          var dcls = it.diff == null || it.status === 'flat' || Math.abs(it.diff) < Math.pow(10, -it.digits) / 2 ? '' : ((it.diff > 0) === !!it.higherBetter ? ' good' : ' bad');
          return '<tr><th>' + esc(it.label) + '</th><td class="ed-metric">' + esc(it.metric || '') + '</td>' +
            '<td><b>' + val(it.cur, it) + '</b><span class="ed-sub">' + (it.curSub || '') + '</span></td>' +
            '<td><b>' + (it.hasPrev ? val(it.prev, it) : '–') + '</b><span class="ed-sub">' + (it.hasPrev ? it.prevSub || '' : '') + '</span></td>' +
            '<td class="ed-diff' + dcls + '">' + diff + '</td>' +
            '<td>' + (b ? '<span class="ed-badge ' + b[1] + '">' + b[0] + '</span>' : '–') + '</td></tr>';
        }).join('') + '</tbody></table>' +
        // 安全運転スコアは、表にない警報（脇見・スマホ使用など）でも下がるため、その内訳を添える
        (function () {
          var ks = Object.keys(e.crit || {}).sort(function (a, b) { return e.crit[b] - e.crit[a]; });
          return ks.length ? '<p class="ed-crit">安全運転スコアを下げた警報（当月）：' + esc(ks.map(function (k) { return k + ' ' + e.crit[k] + '回'; }).join('・')) + '</p>' : '';
        })() + '</section>';

      // ---- 良かった点（伝える内容の7割。CONFIG.edu.praiseCount 件まで、良い順に挙げる） ----
      var good = [];
      if (fuel && fuel.status === 'better') good.push('燃費が ' + fuel.cur.toFixed(2) + ' km/L（' + pw + '比 ' + signed(fuel.pct, 1) + '%）に改善しました。');
      if (e.score != null && e.prevScore != null && e.score > e.prevScore) good.push('安全運転スコアが ' + e.score + '点（' + pw + '比 +' + (e.score - e.prevScore) + '点）に上がりました。');
      var zeros = E.zeroGood.map(function (k) { return byKey[k]; }).filter(function (it) { return it && it.cur === 0; });
      var keep = zeros.filter(function (it) { return !it.hasPrev || it.prev === 0; }), gone = zeros.filter(function (it) { return it.hasPrev && it.prev > 0; });
      if (gone.length) good.push(gone.map(function (it) { return it.label; }).join('・') + 'が 0 件になりました。');
      if (keep.length) good.push(keep.map(function (it) { return it.label; }).join('・') + 'の検知 0 件を維持できています。');
      // 減った項目（減った割合の大きい順に2つまで）
      items.filter(function (it) { return it.key !== 'fuel' && it.status === 'better' && it.pct != null && it.cur > 0; })
        .sort(function (a, b) { return a.pct - b.pct; }).slice(0, 2).forEach(function (it) {
          var drv = /^(brake|accel|corner|speed|tailgate|me)$/.test(it.key);
          good.push(it.label + 'が ' + pw + 'より ' + signed(it.pct, 0) + '% 減り、' + (drv ? '安定した運転ができています。' : 'よく意識できています。'));
        });
      if (byKey.drive && byKey.drive.cur === 0 && e.activeDays) good.push(driveTxt('{h}を超える連続運転はなく、休憩をしっかりとれています。'));
      if (e.score != null && e.score >= S.okScore && !(e.prevScore != null && e.score > e.prevScore)) good.push('安全運転スコアは ' + e.score + '点で、良好な水準です。');
      if (fuel && fuel.status === 'flat') good.push('燃費は ' + fuel.cur.toFixed(2) + ' km/L で、' + pw + 'と同じ水準を保てています。');
      good.push(e.activeDays + '日間・' + num(e.km) + ' km の運行、お疲れさまでした。');
      good = good.slice(0, E.praiseCount || 5);

      // ---- 改善してほしい点（伝える内容の3割。いちばん大事な1点だけに絞る） ----
      var cand = items.filter(function (it) { return it.key !== 'fuel' && it.cur > 0 && it.weight; }).sort(function (a, b) {
        return ((b.status === 'warn' ? 100 : 0) + b.weight) - ((a.status === 'warn' ? 100 : 0) + a.weight) || b.cur - a.cur;
      });
      var main = cand[0], I0 = main && E.items[main.key];
      var improve = main
        ? '<p class="ed-imp-title">' + esc(driveTxt(I0.title)) + '</p><p>' + esc(driveTxt(I0.body)) + '</p>'
        : '<p class="ed-imp-title">この調子で安全運転を続けましょう。</p>';

      // 内容を「良かった点」7：「改善してほしい点」3 にするため、枠の幅も 7:3
      h += '<section class="ed-two ed-praise"><div class="ed-box ed-good"><h3><i class="ed-ico ed-ico-ok"></i>良かった点</h3><ul>' +
        good.map(function (g) { return '<li>' + esc(g) + '</li>'; }).join('') + '</ul></div>' +
        '<div class="ed-box ed-improve"><h3><i class="ed-ico ed-ico-target"></i>改善してほしい点</h3>' + improve + '</div></section>';

      // ---- 燃費改善アドバイス ----
      h += '<section class="ed-box ed-fuel"><h3><i class="ed-ico ed-ico-fuel"></i>燃費改善アドバイス</h3><div class="ed-fuel-body">' +
        '<div class="ed-fuel-now"><span>' + (m.fullMonth ? '今月' : '期間') + 'の燃費</span><strong>' + (e.kpl == null ? '–' : e.kpl.toFixed(2)) + '<small>km/L</small></strong></div>' +
        '<div class="ed-fuel-cmp' + (fuel && fuel.status === 'better' ? '' : fuel && fuel.status === 'warn' ? ' bad' : ' flat') + '"><span>' + pw + '比</span>' +
        (fuel && fuel.diff != null ? '<strong>' + signed(fuel.diff, 2) + ' km/L</strong><small>（' + signed(fuel.pct, 1) + '%）</small>' : '<strong>–</strong>') + '</div>' +
        '<div class="ed-fuel-tips"><p>燃費をさらに良くするためのポイント</p><ul>' + E.fuelTips.map(function (t) { return '<li>' + esc(t) + '</li>'; }).join('') + '</ul></div>' +
        '</div>' + (e.kpl == null ? '<p class="ed-sm">※燃料のデータが取れない車両のため、燃費は表示できません。</p>' : '') + '</section>';

      // ---- コメント欄（画面で入力して印刷するか、印刷してから手書き） ----
      h += '<section class="ed-two ed-comments">' +
        '<div class="ed-box"><h3><i class="ed-ico ed-ico-msg"></i>管理者からのコメント</h3><div class="ed-write" contenteditable="true"></div></div>' +
        '<div class="ed-box"><h3><i class="ed-ico ed-ico-msg"></i>ドライバーの振り返り・次月の目標</h3><div class="ed-write" contenteditable="true"></div></div></section>';

      h += '<footer class="ed-foot">※件数はテレマティクス・車載カメラの検知記録に基づきます。燃費は燃料使用量の記録から計算' + (isDev ? '' : '（複数の車両に乗った場合は、走行距離の割合で按分）') +
        'しています。走行条件（道路・天候・積載など）も踏まえてご確認ください。</footer></article>';
      return h;
    }
    function renderEdu() {
      var who = $('tk-mr-who').value;
      var rows = who ? monthly.rows.filter(function (r) { return r.id === who; })
        : monthly.rows.slice().sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'ja'); });
      $('tk-mr-out').innerHTML = '<div class="ed-wrap">' + rows.map(function (r) { return eduSheetHtml(monthly, r); }).join('') + '</div>';
    }

    function renderMonthly() {
      if (!monthly || !monthly.rows.length) { $('tk-mr-out').innerHTML = ''; return; }
      if (isEdu()) { renderEdu(); return; }
      var who = $('tk-mr-who').value;
      var sel = who ? monthly.rows.filter(function (r) { return r.id === who; })[0] : null;
      var m = sel ? personView(monthly, sel) : monthly;
      var F = m.fleet, S = CONFIG.score, isDev = m.unit === 'device', P = m.person;
      var last = addDays(m.toExcl, -1), prevLast = addDays(m.from, -1);
      var mainCats = m.cats.filter(function (c) { return c.group !== 'me'; });
      var meCats = m.cats.filter(function (c) { return c.group === 'me'; });
      // スコア減点の警報（衝突警告〜居眠り）の列。「表示する項目」で外した時は出さない
      var mrSc = m.hasScore && !hiddenCats.sc;
      var title = m.fullMonth ? m.from.getFullYear() + '年' + (m.from.getMonth() + 1) + '月' : ymdJ(m.from) + '〜' + ymdJ(last);
      var now = new Date();
      prevWord = m.fullMonth ? '前月の期間' : '前の期間';
      var kmLabel = m.fullMonth ? (m.from.getMonth() + 1) + '月の走行距離' : '総走行距離';

      var h = '<article class="mr-report">' +
        '<header class="mr-head"><div><h1>ドライバー安全 月次レポート　' + esc(title) + (P ? '　' + esc(P.name) : '') + '</h1>' +
        (P ? '<p class="mr-who">' + (isDev ? '車両：' + esc(P.name) + '　／　乗ったドライバー：' + esc(Object.keys(P.drvs).map(function (id) { return m.userName[id] || id; }).join('、') || '不明')
          : 'ドライバー：' + esc(P.name) + '　／　乗った車両：' + esc(Object.keys(P.devs).map(function (id) { return m.devName[id] || id; }).join('、'))) + '</p>' : '') +
        '<p>期間：' + ymdJ(m.from) + '（' + WEEK[m.from.getDay()] + '）〜' + ymdJ(last) + '（' + WEEK[last.getDay()] + '）' + m.nDays + '日間' +
        '　／　' + prevWord + '：' + md(m.prevFrom) + '〜' + md(prevLast) +
        '　／　グループ：' + esc(m.groupName) + '　／　集計単位：' + (isDev ? '車両' : 'ドライバー') + '</p></div>' +
        '<p class="mr-made">作成：' + ymdJ(now) + ' ' + pad(now.getHours()) + ':' + pad(now.getMinutes()) + '</p></header>';

      // ---- サマリー ----
      var kpi = function (label, value, sub) { return '<div class="mr-kpi"><span>' + label + '</span><strong>' + value + '</strong>' + (sub || '') + '</div>'; };
      h += '<section class="mr-sec"><h2>サマリー</h2><div class="mr-kpis">' +
        (P ? kpi('運行日数', P.activeDays + '<small>日</small>', '<span class="mr-diff">' + m.nDays + '日間のうち</span>')
          : kpi('点呼対象', m.rows.length + (isDev ? '台' : '人'), '<span class="mr-diff">運行のべ ' + m.rows.reduce(function (a, r) { return a + r.activeDays; }, 0) + '日</span>')) +
        kpi(kmLabel, num(F.km) + '<small>km</small>', '<span class="mr-diff">' + prevWord + ' ' + num(F.prevKm) + 'km' +
          (F.prevKm > 0 ? '（' + (F.km >= F.prevKm ? '+' : '') + Math.round((F.km / F.prevKm - 1) * 100) + '%）' : '') + '</span>') +
        (m.hasScore ? kpi('安全スコア', '<b class="' + scoreCls(F.score) + '">' + (F.score == null ? '–' : F.score) + '</b><small>点</small>', diffHtml(F.score, F.prevScore, 0, false, '点')) : '') +
        mainCats.map(function (c) {
          var cc = F.c[c.key];
          return kpi(esc(c.label), cc.cur + '<small>回</small><em>' + fmt1(rate(cc.cur, F.km)) + '/100km</em>', diffHtml(rate(cc.cur, F.km), rate(cc.prev, F.prevKm), 1, true, ''));
        }).join('') +
        (F.hasRuns ? kpi('輸送回数', F.runs + '<small>回</small>', '<span class="mr-diff">2回の日 ' + F.runDays2 + '・1回の日 ' + F.runDays1 + (P ? '' : '（のべ）') + '</span>') : '') +
        kpi(driveTxt('休憩不足（{h}超）'), F.driveOverDays + '<small>日（のべ）</small>', '') +
        (isDev ? kpi('平均燃費', (F.kpl == null ? '–' : F.kpl.toFixed(2)) + '<small>km/L</small>', '') : '') +
        '</div></section>';

      // ---- 日別の推移 ----
      var scope = P ? '' : '（全体）';
      h += '<section class="mr-sec mr-keep"><h2>日別の推移</h2><h3>警報件数' + scope + '</h3>' + mrStackChart(m);
      if (m.hasScore) h += '<h3>安全スコア' + scope + '<span class="mr-note">点線：' + S.okScore + '点（緑の下限）・' + S.lowScore + '点（黄の下限）</span></h3>' + mrScoreChart(m);
      h += '</section>';

      // ---- 車両（ドライバー）別の一覧 ----
      var th = '<th class="l">' + (isDev ? '車両' : 'ドライバー') + '</th>' +
        (isDev ? '<th>ODO<br>開始<br><small>' + md(m.from) + ' 0:00</small></th><th>ODO<br>終了<br><small>' + md(last) + ' 24:00</small></th><th>ODO<br>距離差<br><small>km</small></th>' : '') +
        '<th>走行<br>距離<br><small>km</small></th><th>運行<br>日数<br><small>日</small></th>' +
        (F.hasRuns || monthly.fleet.hasRuns ? '<th>輸送回数<br><small>回<br>(2回/1回の日)</small></th>' : '') +
        mainCats.map(function (c) { return '<th>' + mrHead(c) + '<br><small>回<br>(/100km)</small></th>'; }).join('') +
        (meCats.length ? '<th>モービル<br>アイ<br><small>回</small></th>' : '') +
        (mrSc ? '<th class="l">スコア減点<br>の警報<br><small>回</small></th>' : '') +
        '<th>休憩<br>不足<br><small>日数</small></th>' +
        (m.hasScore ? '<th>安全<br>スコア<br><small>点<br>(' + prevWord + ')</small></th><th>' + CONFIG.score.okScore + '点<br>未満<br><small>日数</small></th>' : '') +
        (isDev ? '<th>燃費<br><small>km/L</small></th>' : '');
      var body = m.rows.map(function (r) {
        var odoDiff = r.odoStart != null && r.odoEnd != null ? r.odoEnd - r.odoStart : null;
        var sub = isDev ? Object.keys(r.drvs).map(function (id) { return m.userName[id] || id; }) : Object.keys(r.devs).map(function (id) { return m.devName[id] || id; });
        return '<tr><td class="l"><b>' + esc(r.name) + '</b>' + (sub.length ? '<div class="mr-sub">' + esc(sub.slice(0, 3).join('、') + (sub.length > 3 ? ' ほか' + (sub.length - 3) : '')) + '</div>' : '') + '</td>' +
          (isDev ? '<td>' + num(r.odoStart) + '</td><td>' + num(r.odoEnd) + '</td><td>' + num(odoDiff) + '</td>' : '') +
          '<td>' + num(r.km) + '</td><td>' + r.activeDays + '</td>' +
          (F.hasRuns || monthly.fleet.hasRuns ? '<td>' + (r.hasRuns ? r.runs + ' <small>(' + r.runDays2 + '/' + r.runDays1 + ')</small>' : '–') + '</td>' : '') +
          // 回数と /100km を2段にして列の幅を詰める
          mainCats.map(function (c) { var n = r.c[c.key].cur; return '<td>' + n + '<div class="mr-sub">(' + fmt1(rate(n, r.km)) + ')</div></td>'; }).join('') +
          (meCats.length ? '<td>' + meCats.reduce(function (a, c) { return a + r.c[c.key].cur; }, 0) + '</td>' : '') +
          (mrSc ? '<td class="l mr-cause">' + mrScText(r) + '</td>' : '') +
          '<td' + (r.driveOverDays ? ' class="bad"' : '') + '>' + r.driveOverDays + '</td>' +
          (m.hasScore ? '<td><b class="' + scoreCls(r.score) + '">' + r.score + '</b> <small>(' + (r.prevScore == null ? '–' : r.prevScore) + ')</small></td><td>' + r.lowDays + '</td>' : '') +
          (isDev ? '<td>' + (r.kpl == null ? '–' : r.kpl.toFixed(2)) + '</td>' : '') + '</tr>';
      }).join('');
      h += '<section class="mr-sec"><h2>' + (P ? '期間の合計' : (isDev ? '車両' : 'ドライバー') + '別の一覧<span class="mr-note">安全スコアの低い順</span>') + '</h2>' +
        '<div class="mr-scroll"><table class="mr-table mr-num mr-wide"><thead><tr>' + th + '</tr></thead><tbody>' + body + '</tbody></table></div>' +
        (isDev ? '<p class="mr-note">ODO：オドメーターの値（期間の初めの0時と、最終日の24時の時点）。走行距離：期間内のトリップの合計。両者は記録の方法が違うため、少し差が出ることがあります。「–」はデータが取れなかったものです。</p>'
          : (m.unknownKm > 0 ? '<p class="mr-note">ドライバーが分からない走行 ' + num(m.unknownKm) + ' km は、この一覧に含みません（サマリーには含みます）。</p>' : '')) +
        '</section>';

      // ---- 1人（1台）の時：警報の内訳と日ごとの記録 ----
      if (P) {
        var critP = Object.keys(P.crit).sort(function (a, b) { return P.crit[b] - P.crit[a]; }).map(function (k) { return k + ' ' + P.crit[k] + '回'; }).join('・');
        h += '<section class="mr-sec"><h2>安全スコアを下げた警報の内訳</h2><p>' + (m.hasScore ? (critP || 'なし（期間中、スコアを下げる警報はありませんでした）') : 'スコアに使う警報のルールが見つからないため、表示できません。') +
          (P.driveOverDays ? '　／　休憩不足 ' + P.driveOverDays + '日（最長 ' + fmtDur(P.maxCont) + '）' : '') + '</p></section>';
        h += mrDailyHtml(m);
      }

      // ---- 重点的に確認したい対象（全体の時だけ） ----
      var focus = P ? [] : m.rows.filter(function (r) { return (r.score != null && r.score < S.okScore) || r.driveOverDays > 0; }).slice(0, CONFIG.monthly.topN);
      if (!P) h += '<section class="mr-sec mr-keep"><h2>重点的に確認したい' + (isDev ? '車両' : 'ドライバー') + '<span class="mr-note">安全スコアが' + S.okScore + '点未満、または休憩不足があった対象（上位' + CONFIG.monthly.topN + '件）</span></h2>';
      if (P) { /* 個人の時は出さない */ }
      else if (!focus.length) h += '<p>該当なし。期間中、安全スコアはすべて' + S.okScore + '点以上で、休憩不足もありませんでした。</p>';
      else {
        h += '<table class="mr-table"><thead><tr><th class="l">' + (isDev ? '車両' : 'ドライバー') + '</th><th class="l">安全スコア</th><th class="l">スコアを下げた警報の内訳</th><th class="l">休憩不足</th></tr></thead><tbody>' +
          focus.map(function (r) {
            var crit = Object.keys(r.crit).sort(function (a, b) { return r.crit[b] - r.crit[a]; }).map(function (k) { return k + ' ' + r.crit[k] + '回'; }).join('・');
            return '<tr><td class="l"><b>' + esc(r.name) + '</b></td>' +
              '<td class="l">' + (r.score == null ? '–' : '<b class="' + scoreCls(r.score) + '">' + r.score + '点</b>（' + prevWord + ' ' + (r.prevScore == null ? '–' : r.prevScore + '点') + '）') + '</td>' +
              '<td class="l mr-wrap">' + (crit || 'なし') + '</td>' +
              '<td class="l">' + (r.driveOverDays ? r.driveOverDays + '日（最長 ' + fmtDur(r.maxCont) + '）' : 'なし') + '</td></tr>';
          }).join('') + '</tbody></table>';
      }
      if (!P) h += '</section>';

      if (m.withNotes) h += mrNotesHtml(m);

      h += '<footer class="mr-foot"><p>※' + esc(CONFIG.categories.filter(function (c) { return c.group !== 'me'; }).map(function (c) { return c.label; }).join('・')) + 'は、ドライバー安全レポートの「判定に使うルール」で選んだルールの警報の回数です。/100km は走行100kmあたりの回数です。</p>' +
        (m.hasScore ? '<p>※安全スコアはヒートマップダッシュボードと同じ計算です（危険度の高い警報（脇見・スマホ・居眠り・衝突など）と速度超過で計算・脇見：2秒以上を1回につき減点1・100点満点。' + S.okScore + '点以上＝緑、' + S.lowScore + '点以上＝黄、それ未満＝赤）。</p>' : '') +
        (monthly.fleet.hasRuns ? '<p>※輸送回数：拠点（車両を夜に止めている場所。走行記録から自動で判定）を出て' + CONFIG.runs.minAwayKm + 'km以上走り、拠点に戻った回数です。その日のうちに拠点に戻らなかった配送も1回と数えます。</p>' : '') +
        '<p>' + esc(driveTxt('※休憩不足：1日の中で連続運転が{h}を超え、合計{brk}分以上（1回{unit}分以上）の休憩がなかった日の数です。')) + '</p>' +
        '<p>※数値は確認の補助です。走行条件（道路・天候・積載など）も踏まえて管理者が判断してください。</p></footer></article>';
      $('tk-mr-out').innerHTML = h;
    }

    function printMonthly() {
      if (!monthly) return;
      var old = document.title;
      var sel = $('tk-mr-who').selectedOptions[0];
      document.title = (isEdu() ? '安全運転レポート_' : 'ドライバー安全月次レポート_') + ymd(monthly.from) + '_' + ymd(addDays(monthly.toExcl, -1)) +
        ($('tk-mr-who').value && sel ? '_' + sel.textContent.replace(/[\\\/:*?"<>|\s]+/g, '') : '');
      window.print();
      setTimeout(function () { document.title = old; }, 1000);
    }

    function bindUi() {
      $('tk-monthly').addEventListener('click', openMonthly);
      $('tk-centers').addEventListener('click', openCenters);
      $('tk-mr-back').addEventListener('click', closeMonthly);
      $('tk-mr-make').addEventListener('click', makeMonthly);
      $('tk-mr-pdf').addEventListener('click', printMonthly);
      $('tk-mr-who').addEventListener('change', function () { mrMsg(''); renderMonthly(); });   // 取り直さずに表示だけ切り替える
      // 様式（管理者用／運転手教育用）。このブラウザに保存し、取り直さずに表示だけ切り替える
      if (store.get(MR_STYLE_KEY) === 'edu') $('tk-mr-style').value = 'edu';
      $('tenko').classList.toggle('edu-mode', isEdu());
      $('tk-mr-style').addEventListener('change', function () {
        store.set(MR_STYLE_KEY, $('tk-mr-style').value);
        $('tenko').classList.toggle('edu-mode', isEdu());
        renderMonthly();
      });
      $('tk-mr-notes').addEventListener('change', function () {
        store.set(MR_NOTES_KEY, $('tk-mr-notes').checked);
        if (monthly) { monthly.withNotes = $('tk-mr-notes').checked; renderMonthly(); }
      });
      Array.prototype.forEach.call(document.querySelectorAll('[data-mr-preset]'), function (b) {
        b.addEventListener('click', function () { mrPreset(b.getAttribute('data-mr-preset')); });
      });
      $('tk-mr-to').max = ymd(addDays(new Date(), -1));
      $('tk-mr-from').max = ymd(addDays(new Date(), -1));
      syncCatHeaders();   // 項目の列の見出し（表示する項目だけ）
      var T = CONFIG.thresholds;
      $('tk-rule').textContent = '※判定条件：走行100kmあたりの発生回数を本人の過去' + CONFIG.baselineDays + '日間と比較。' +
        '「注意」＝前日' + T.minCount + '回以上かつ平均の' + T.upRatio + '倍以上、' +
        '「改善」＝平均の' + T.downRatio + '倍以下（普段なら前日の距離で1回以上出ている人のみ）、' +
        '前日' + CONFIG.minDistanceKm + 'km未満は「参考」。';
      // 安全スコアの内訳（計算に使う CONFIG.score から作る。重みを変えればここも変わる）
      var S = CONFIG.score, seen = {};
      var wl = S.types.filter(function (t) { return t.label && (t.sev === 'crit' || t.score) && !seen[t.label] && (seen[t.label] = 1); })
        .sort(function (a, b) { return b.w - a.w; })
        .map(function (t) { return t.label + ' ' + t.w + (t.minSec ? '（' + t.minSec + '秒以上）' : ''); });
      $('tk-scorerule').textContent = '※安全スコアの内訳：1回あたりの減点＝' + wl.join('・') + '。' +
        '前日の減点の合計を走行100kmあたりに直して点数にします（減点0なら100点。例：200km走って減点10なら100kmあたり5で' +
        Math.round(100 * Math.exp(-5 / 20)) + '点）。走行' + S.minKm + 'km未満の日は' + S.minKm + 'kmとして計算。' +
        S.okScore + '点以上＝緑、' + S.lowScore + '点以上＝黄、それ未満＝赤で、' + S.okScore + '点未満は「注意」。' +
        'モービルアイの警報と、急ブレーキ・急加速などは安全スコアに入れません。';
      $('tk-date').value = ymd(addDays(new Date(), -1));
      $('tk-date').max = ymd(new Date());
      $('tk-reload').addEventListener('click', load);
      $('tk-date').addEventListener('change', load);
      $('tk-unit').addEventListener('change', load);
      $('tk-filter').addEventListener('change', render);
      $('tk-group').addEventListener('change', function () {
        store.set(GROUP_STORE_KEY, $('tk-group').value);
        $('tk-fdev').value = '';
        $('tk-fdrv').value = '';
        load();
      });
      $('tk-fdev').addEventListener('change', render);
      $('tk-fdrv').addEventListener('change', render);

      // モービルアイの表示（チェックボックスは「判定に使うルール」のモービルアイの段にある）
      syncMeHeader();
      syncDriveHeader();

      $('tk-print').addEventListener('click', function () { window.print(); });
      $('tk-csv').addEventListener('click', exportCsv);
      // CSV出力・印刷・センターの確認のボタンを、「集計単位」のプルダウンと同じ幅・高さにそろえる
      // （文字が入りきらない時だけ、入る幅まで広げる）
      var syncSmallBtns = function () {
        var sel = $('tk-unit'), w = sel.offsetWidth, h = sel.offsetHeight;
        if (!w) return;   // 画面が隠れている時は測れない
        ['tk-csv', 'tk-print', 'tk-centers'].forEach(function (id) {
          var b = $(id);
          b.style.width = 'auto'; b.style.height = h + 'px';
          b.style.width = Math.max(w, b.scrollWidth + 2) + 'px';
        });
      };
      syncSmallBtns();
      window.addEventListener('resize', syncSmallBtns);
      if (document.fonts && document.fonts.ready) document.fonts.ready.then(syncSmallBtns);

      $('tk-diag-body').addEventListener('click', function (ev) {
        // 表示する項目：「すべて選択」「すべて外す」
        var pick = ev.target.dataset && ev.target.dataset.catpick;
        if (pick) {
          hiddenCats = {};
          if (pick === 'none') { mainCatCfgs().forEach(function (c) { hiddenCats[c.key] = 1; }); hiddenCats.sc = 1; }
          store.set(HIDECATS_STORE_KEY, Object.keys(hiddenCats));
          Array.prototype.forEach.call(document.querySelectorAll('#tenko .tk-catpick-cb'), function (cb) { cb.checked = pick === 'all'; });
          reloadSoon();
          return;
        }
        var unitTo = ev.target.dataset && ev.target.dataset.unit;
        if (!unitTo) return;
        $('tk-unit').value = unitTo;
        load();
      });
      $('tk-diag-body').addEventListener('change', function (ev) {
        if (ev.target.id === 'tk-showme') {
          showMe = ev.target.checked;
          store.set(SHOWME_STORE_KEY, showMe);
          syncMeHeader();
          load();
          return;
        }
        if (ev.target.id === 'tk-drive-preset') {
          if (ev.target.value === '') return;
          setDrivePreset(+ev.target.value);
          store.set(DRIVE_STORE_KEY, +ev.target.value);
          syncDriveHeader();
          load();
          return;
        }
        if (ev.target.classList.contains('tk-catpick-cb')) {
          if (ev.target.checked) delete hiddenCats[ev.target.value]; else hiddenCats[ev.target.value] = 1;
          store.set(HIDECATS_STORE_KEY, Object.keys(hiddenCats));
          reloadSoon();
          return;
        }
        if (!ev.target.classList.contains('tk-rule')) return;
        var key = ruleStoreKey($('tk-group').value);
        var ov = store.get(key) || {};
        if (ev.target.value) ov[ev.target.dataset.key] = ev.target.value;
        else delete ov[ev.target.dataset.key];
        store.set(key, ov);
        load();
      });

      // 名前クリックでグラフのポップアップ
      $('tk-body').addEventListener('click', function (ev) {
        if (!ev.target.closest('.tk-name-link')) return;
        var x = rowFromEvent(ev); if (!x) return;
        openChart(x.row);
      });
      $('tk-modal-close').addEventListener('click', closeChart);
      syncLabelSwitch();
      $('tk-labelby').addEventListener('click', function (ev) {
        var b = ev.target.closest('button[data-label]'); if (!b) return;
        labelBy = b.getAttribute('data-label');
        store.set(LABEL_STORE_KEY, labelBy);
        syncLabelSwitch(); render();
      });
      $('tk-modal-body').addEventListener('click', function (ev) {
        if (ev.target.id === 'tk-to-heatmap') goHeatmap();
        else if (ev.target.getAttribute && ev.target.getAttribute('data-day') != null) goHeatmap(+ev.target.getAttribute('data-day'));
      });
      $('tk-modal').addEventListener('click', function (ev) { if (ev.target.id === 'tk-modal') closeChart(); });
      document.addEventListener('keydown', function (ev) { if (ev.key === 'Escape' && !$('tk-modal').hidden) closeChart(); });
      $('tk-modal-body').addEventListener('mousemove', function (ev) {
        var tip = $('tk-tip');
        if (!ev.target.classList || !ev.target.classList.contains('tk-hit')) { tip.hidden = true; return; }
        var box = $('tk-modal-box').getBoundingClientRect();
        tip.textContent = ev.target.getAttribute('data-tip');
        tip.hidden = false;
        tip.style.left = (ev.clientX - box.left + 12) + 'px';
        tip.style.top = (ev.clientY - box.top + $('tk-modal-box').scrollTop - 30) + 'px';
      });
      $('tk-modal-body').addEventListener('mouseleave', function () { $('tk-tip').hidden = true; });

      // 月次レポートの警報件数のグラフ：マウスを乗せると何の警報か（件数とその日の内訳）を出す
      var mrTip = document.createElement('div');
      mrTip.className = 'mr-tip'; mrTip.hidden = true;
      $('tk-mr').appendChild(mrTip);   // 月次レポートの画面では #tk-mr 以外が隠れるため、その中に置く
      $('tk-mr-out').addEventListener('mousemove', function (ev) {
        var t = ev.target;
        if (!t.classList || !t.classList.contains('mr-hit')) { mrTip.hidden = true; return; }
        mrTip.innerHTML = mrStackTipHtml(+t.getAttribute('data-d'), t.hasAttribute('data-s') ? +t.getAttribute('data-s') : null);
        mrTip.hidden = false;
        // 画面の右端・下端からはみ出さないように位置を決める
        var w = mrTip.offsetWidth, h = mrTip.offsetHeight;
        var left = ev.clientX + 14, top = ev.clientY + 14;
        if (left + w > window.innerWidth - 8) left = ev.clientX - w - 14;
        if (top + h > window.innerHeight - 8) top = Math.max(8, ev.clientY - h - 14);
        mrTip.style.left = left + 'px'; mrTip.style.top = top + 'px';
      });
      $('tk-mr-out').addEventListener('mouseleave', function () { mrTip.hidden = true; });

      var body = $('tk-body');
      body.addEventListener('input', function (ev) {
        if (!ev.target.classList.contains('tk-comment')) return;
        var x = rowFromEvent(ev); if (!x) return;
        var val = ev.target.value;
        autoGrow(ev.target);
        saveNote(x.row, { comment: val });
        var edited = val !== x.row.templateComment;
        ev.target.classList.toggle('edited', edited);
        x.tr.querySelector('.tk-reset').hidden = !edited;
        x.tr.querySelector('.print-only').textContent = val;
      });
      body.addEventListener('click', function (ev) {
        if (!ev.target.classList.contains('tk-reset')) return;
        var x = rowFromEvent(ev); if (!x) return;
        saveNote(x.row, { comment: null });
        render();
      });
      body.addEventListener('change', function (ev) {
        if (!ev.target.classList.contains('tk-check')) return;
        var x = rowFromEvent(ev); if (!x) return;
        saveNote(x.row, { checked: ev.target.checked });
        render();
      });
    }

    return {
      initialize: function (freshApi, freshState, callback) {
        api = freshApi; state = freshState;
        bindUi();
        callback();
      },
      focus: function (freshApi, freshState) {
        api = freshApi; state = freshState;
        // 画面が表示されてから、右下のボタンの大きさをプルダウンに合わせ直す（隠れている間は測れないため）
        setTimeout(function () { window.dispatchEvent(new Event('resize')); }, 0);
        loadGroups().then(load);
      },
      blur: function () { }
    };
  }

  geotab.addin.tenkoReport = function () { return createApp(); };

  // ===== デモモード（ローカルで開いた時 / ?demo=1）=========================
  function mulberry32(a) {
    return function () {
      a |= 0; a = a + 0x6D2B79F5 | 0;
      var t = Math.imul(a ^ a >>> 15, 1 | a);
      t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t;
      return ((t ^ t >>> 14) >>> 0) / 4294967296;
    };
  }
  function hash(s) { var h = 2166136261; for (var i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); } return h; }
  function poisson(rng, lambda) { var L = Math.exp(-lambda), k = 0, p = 1; do { k++; p *= rng(); } while (p > L); return k - 1; }

  function makeDemoApi() {
    // base: 平常時の100kmあたり発生率, day: 前日だけ変える値, km: 1日の走行距離
    var people = [
      { last: '山田', first: '太郎', plate: '品川 100 あ 12-01', base: { brake: 0.4, accel: 0.3, speed: 0.5 }, day: { brake: 3.0 } },
      { last: '佐藤', first: '次郎', plate: '品川 100 あ 12-02', base: { brake: 0.5, accel: 0.4, speed: 2.2 }, day: { speed: 0 } },
      { last: '鈴木', first: '花子', plate: '品川 100 あ 12-03', base: { brake: 0.1, accel: 0.1, speed: 0.1 }, day: { brake: 0, accel: 0, speed: 0 } },
      { last: '高橋', first: '健',   plate: '品川 100 あ 12-04', base: { brake: 0.6, accel: 0.5, speed: 0.6 }, day: { accel: 2.6, speed: 2.0, hmw: 2.5 } },
      { last: '田中', first: '誠',   plate: '品川 100 あ 12-05', base: { brake: 0.7, accel: 0.6, speed: 0.8 }, day: { brake: 0.8, accel: 0.6, speed: 0.8 } },
      { last: '伊藤', first: '美咲', plate: '品川 100 あ 12-06', base: { brake: 0.5, accel: 0.5, speed: 0.5 }, day: {}, dayKm: 12 },
      { last: '渡辺', first: '翔',   plate: '品川 100 あ 12-07', base: { brake: 0.9, accel: 0.4, speed: 0.6 }, day: { brake: 1.0, accel: 0.5, speed: 0.6 } },
      { last: '中村', first: '大輔', plate: '品川 100 あ 12-08', base: { brake: 1.8, accel: 0.6, speed: 0.4 }, day: { brake: 0, accel: 0.6 } }
    ];
    var ruleOf = { brake: 'RuleHarshBrakingId', accel: 'RuleJackrabbitStartsId', speed: 'RulePostedSpeedingId',
      corner: 'RuleHarshCorneringId', stop: 'demo-cam-stop', tailgate: 'demo-cam-tailgate', belt: 'RuleSeatbeltId',
      smoke: 'demo-cam-smoke', idle: 'RuleIdlingId',
      fcw: 'demo-me-fcw', hmw: 'demo-me-hmw', ldw: 'demo-me-ldw-r', pcw: 'demo-me-pcw', shield: 'demo-me-shield-l' };
    // 平常時の発生率（デモ）：モービルアイと、追加した項目（スマホは下の CAM で作る）
    var ME_BASE = { fcw: 0.1, hmw: 0.4, ldw: 0.3, pcw: 0.05, shield: 0.5,
      corner: 0.4, stop: 0.2, tailgate: 0.3, belt: 0.1, smoke: 0.1, idle: 1.0 };
    // 前日だけ変える値（デモ）：山田は急旋回、田中は一時停止無視、中村はアイドリングが多い
    people[0].day.corner = 2.5; people[4].day.stop = 2.0; people[7].day.idle = 4.0;
    // カメラの重大な警報（安全スコア用・デモ）：脇見とスマホ使用。高橋は前日に脇見が多い
    var CAM = { distract: { rule: 'demo-cam-distract', base: 0.6 }, phone: { rule: 'demo-cam-phone', base: 0.15 } };
    var CAM_DAY = { 3: { distract: 4.0, phone: 1.0 }, 0: { distract: 1.5 } };
    var lastData = null;
    // 車両ごとの燃費（デモ）。日によって少し揺らし、山田の車両は前日だけ悪くする
    function fuelKpl(vi, startIso) {
      var d = new Date(startIso), r = mulberry32(hash(ymd(d) + ':f' + vi))();
      var isLast = lastTarget && ymd(d) === ymd(lastTarget);
      return (4.5 + vi * 0.5) * (0.92 + r * 0.16) * (isLast && vi === 0 ? 0.75 : 1);
    }
    var lastTarget = null;

    function build(from, to) {
      var target = addDays(new Date(to.getTime() - 1), 0);
      target.setHours(0, 0, 0, 0);
      lastTarget = target;
      var out = { trips: [], ex: {} };
      for (var d = new Date(from); d < to; d = addDays(d, 1)) {
        var isTarget = d.getTime() === target.getTime();
        people.forEach(function (p, i) {
          var rng = mulberry32(hash(ymd(d) + ':' + i));
          var km = isTarget && p.dayKm ? p.dayKm : Math.round(110 + rng() * 120);
          // ?demo=nodriver：ドライバー識別が無い状態を再現
          var drv = { id: /nodriver/.test(location.search) && i % 4 ? 'UnknownDriverId' : 'demo-u' + i }, dev = { id: 'demo-d' + i };
          // 走行の予定（[開始時, 開始分, 終了時, 終了分, 距離の割合]）。普段は30分以上の休憩を挟む
          var at = function (h, m) { return new Date(d.getFullYear(), d.getMonth(), d.getDate(), h, m); };
          var plan = [[7, 30, 9, 50, 0.3], [10, 20, 12, 0, 0.25], [13, 10, 15, 30, 0.3], [15, 45, 17, 10, 0.15]];
          // 前日だけ連続運転が4時間を超える人（デモ）：高橋は休憩なしで4時間40分、渡辺は8分の停車だけで4時間12分
          if (isTarget && i === 3) plan = [[7, 30, 12, 10, 0.6], [13, 10, 16, 0, 0.4]];
          if (isTarget && i === 6) plan = [[7, 0, 9, 30, 0.35], [9, 38, 11, 20, 0.3], [12, 30, 15, 0, 0.35]];
          // 止まった場所（デモ）：拠点は車両ごと。普段は「配送先→拠点→配送先→拠点」の2回転、5日に1日くらいは1回で終わる
          // ほとんどの車両は同じセンター（少しずつ違う位置に止める）。車両6だけは別の場所（ドライバーの自宅など）に止めている想定
          var base = i === 6 ? { y: 35.2512, x: 136.9534 } : { y: 35.1702 + (i % 3) * 0.0004, x: 136.9011 + (i % 2) * 0.0005 };
          var single = rng() < 0.2 || plan.length < 4;
          plan.forEach(function (pl, j) {
            var home = j === plan.length - 1 || (!single && j === 1);
            var stop = home ? base : { y: base.y + 0.08 + j * 0.02, x: base.x + 0.1 - j * 0.03 };
            out.trips.push({ device: dev, driver: drv, start: at(pl[0], pl[1]).toISOString(), stop: at(pl[2], pl[3]).toISOString(), distance: km * pl[4],
              stopPoint: { x: stop.x, y: stop.y } });
          });
          Object.keys(ruleOf).forEach(function (k) {
            var base = p.base[k] != null ? p.base[k] : ME_BASE[k];
            var rate = isTarget && p.day[k] != null ? p.day[k] : base;
            var n = isTarget && p.day[k] != null ? Math.round(rate * km / 100) : poisson(rng, rate * km / 100);
            for (var j = 0; j < n; j++) {
              var at = new Date(d.getFullYear(), d.getMonth(), d.getDate(), 8 + Math.floor(rng() * 9), Math.floor(rng() * 60));
              // 車線逸脱は右・左の2ルールに分けて記録（実データと同じ形）
              var rid = k === 'ldw' && j % 2 ? 'demo-me-ldw-l' : ruleOf[k];
              // 続いた時間（デモ）：速度超過は10〜120秒、アイドリングは5〜20分、車間距離不足は3〜20秒
              var dur = k === 'speed' ? 10 + rng() * 110 : k === 'idle' ? 300 + rng() * 900 : k === 'tailgate' ? 3 + rng() * 17 : 0;
              (out.ex[rid] = out.ex[rid] || []).push({ rule: { id: rid }, device: dev, driver: drv, activeFrom: at.toISOString(),
                activeTo: dur ? new Date(at.getTime() + dur * 1000).toISOString() : undefined });
            }
          });
          Object.keys(CAM).forEach(function (k) {
            var dayRate = isTarget && CAM_DAY[i] && CAM_DAY[i][k] != null ? CAM_DAY[i][k] : null;
            var n = dayRate != null ? Math.round(dayRate * km / 100) : poisson(rng, CAM[k].base * km / 100);
            for (var j = 0; j < n; j++) {
              var at2 = new Date(d.getFullYear(), d.getMonth(), d.getDate(), 8 + Math.floor(rng() * 9), Math.floor(rng() * 60));
              var rid2 = CAM[k].rule;
              // 続いた時間（デモ）：1〜7秒
              (out.ex[rid2] = out.ex[rid2] || []).push({ rule: { id: rid2 }, device: dev, driver: drv, activeFrom: at2.toISOString(),
                activeTo: new Date(at2.getTime() + 1000 + Math.floor(rng() * 6000)).toISOString() });
            }
          });
        });
      }
      return out;
    }

    return {
      multiCall: function (calls, ok) {
        // デモのグループ：東京営業所＝車両0〜3、名古屋営業所＝車両4〜7
        var inGroup = function (devId, groups) {
          if (!groups || !groups.length) return true;
          var i = +String(devId).replace('demo-d', '');
          return groups.some(function (g) {
            if (g.id === 'demo-g-east' || g.id === 'demo-g-tokyo') return i < 4;
            if (g.id === 'demo-g-west' || g.id === 'demo-g-nagoya') return i >= 4;
            return true;
          });
        };
        var tripCall = calls.filter(function (c) { return c[1].typeName === 'Trip'; })[0];
        // 2回目の取得（安全スコアの警報・燃料）は、1回目に作ったデータを使う
        var data = tripCall ? (lastData = build(new Date(tripCall[1].search.fromDate), new Date(tripCall[1].search.toDate))) : lastData;
        var groupsOf = function (p) { return p.search && (p.search.groups || (p.search.deviceSearch && p.search.deviceSearch.groups)); };
        var res = calls.map(function (c) {
          var p = c[1], gs = groupsOf(p);
          var oneDev = p.search && p.search.deviceSearch && p.search.deviceSearch.id;   // 車両を1台指定（月次レポート）
          var pick = function (list) { return list.filter(function (x) { return inGroup(idOf(x.device), gs) && (!oneDev || idOf(x.device) === oneDev); }); };
          if (p.typeName === 'Group') return [
            { id: 'GroupCompanyId', name: 'Company Group', children: [{ id: 'demo-g-east' }, { id: 'demo-g-west' }, { id: 'GroupAssetTypeId' }] },
            { id: 'GroupAssetTypeId', name: 'Asset Type', children: [{ id: 'GroupVehicleId' }] },
            { id: 'GroupVehicleId', name: 'Vehicle', children: [] },
            { id: 'demo-g-east', name: '関東エリア', children: [{ id: 'demo-g-tokyo' }] },
            { id: 'demo-g-tokyo', name: '東京営業所', children: [] },
            { id: 'demo-g-west', name: '中部エリア', children: [{ id: 'demo-g-nagoya' }] },
            { id: 'demo-g-nagoya', name: '名古屋営業所（三井物産流通・デモ）', children: [] }
          ];
          if (c[0] === 'GetCoordinates') return [{ x: 136.9013, y: 35.1704 }];   // 住所 → 位置（デモ：デモのセンター）
          if (c[0] === 'GetAddresses') return p.coordinates.map(function (q) {   // 住所（デモ）
            return { formattedAddress: q.y > 35.2 ? '愛知県名古屋市北区（デモ）' : '愛知県名古屋市中村区 ○○町1-2（デモ：センター）' };
          });
          if (p.typeName === 'Trip') return pick(data.trips);
          if (p.typeName === 'Device') return people.map(function (x, i) { return { id: 'demo-d' + i, name: x.plate, groups: [{ id: i < 4 ? 'demo-g-tokyo' : 'demo-g-nagoya' }] }; })
            .filter(function (d) { return inGroup(d.id, gs); });
          if (p.typeName === 'User') return people.map(function (x, i) {
            // 実データと同じく、漢字の名前は firstName に姓・lastName に名が入っている想定
            return { id: 'demo-u' + i, firstName: x.last, lastName: x.first, name: 'demo' + i,
              companyGroups: [{ id: i < 4 ? 'demo-g-tokyo' : 'demo-g-nagoya' }] };
          }).concat([{ id: 'demo-u-extra', firstName: '小林', lastName: '亮', name: 'demo-extra', companyGroups: [{ id: 'demo-g-tokyo' }] }]);
          if (p.typeName === 'ExceptionEvent') return pick(data.ex[p.search.ruleSearch.id] || []);
          // 燃料の累計（デモ）：その時点までに走った距離 ÷ 車両ごとの燃費
          if (p.typeName === 'StatusData') {
            var devId = p.search.deviceSearch.id, t = new Date(p.search.toDate).getTime();
            var vi = +String(devId).replace('demo-d', '');
            // オドメーター（デモ）：車両ごとの初期値＋その時点までの走行距離（単位 m）。車両6はODOのデータなし
            if (/Odometer/.test(p.search.diagnosticSearch.id)) {
              if (vi === 6) return [];
              var odo = (38000 + vi * 12345) * 1000;
              data.trips.forEach(function (tr) { if (idOf(tr.device) === devId && new Date(tr.stop).getTime() <= t) odo += tr.distance * 1000; });
              return [{ data: odo, dateTime: new Date(t).toISOString() }];
            }
            if (vi === 7) return [];   // 燃料データに対応していない車両（デモ）
            var used = 5000 + vi * 300;
            data.trips.forEach(function (tr) {
              if (idOf(tr.device) !== devId || new Date(tr.stop).getTime() > t) return;
              used += tr.distance / fuelKpl(vi, tr.start);
            });
            return [{ data: used, dateTime: new Date(t).toISOString() }];
          }
          if (p.typeName === 'Rule') return [
            { id: 'RuleHarshBrakingId', name: '急ブレーキ' }, { id: 'RuleJackrabbitStartsId', name: '急発進' },
            { id: 'RulePostedSpeedingId', name: '速度超過（制限速度）' }, { id: 'RuleIdlingId', name: 'アイドリング' },
            { id: 'demo-custom-speed', name: '速度超過 80km/h（カスタム）' },
            { id: 'demo-tokyo-brake', name: '急ブレーキ - 東京営業所' },
            { id: 'demo-hb-new', name: 'Harsh Braking (New)' }, { id: 'demo-ha-new', name: 'Harsh Acceleration (New)' },
            { id: 'demo-sp-new', name: 'Speeding (New)' },
            { id: 'demo-me-fcw', name: 'ME追突警報' }, { id: 'demo-me-ufcw', name: 'ME低速時追突警報' },
            { id: 'demo-me-hmw', name: 'ME車間警報' }, { id: 'demo-me-pcw', name: 'ME歩行者警報' },
            { id: 'demo-me-ldw-r', name: 'ME車線逸脱警報-右' }, { id: 'demo-me-ldw-l', name: 'ME車線逸脱警報-左' },
            { id: 'demo-me-tamper', name: 'MEタンパーアラート' },
            { id: 'demo-me-shield-l', name: 'MEシールドプラス PCW L_REAR BACK' }, { id: 'demo-me-shield-r', name: 'MEシールドプラス PCW R_REAR BACK' },
            { id: 'demo-me-pdz-l', name: 'MEシールドプラス PDZ L_REAR BACK' }, { id: 'demo-me-pdz-r', name: 'MEシールドプラス PDZ R_REAR BACK' },
            { id: 'demo-cam-distract', name: 'Distracted Driving' }, { id: 'demo-cam-phone', name: 'Cell Phone Use' },
            { id: 'RuleHarshCorneringId', name: '急ハンドル' }, { id: 'RuleSeatbeltId', name: 'シートベルト' },
            { id: 'demo-cam-stop', name: 'Rolling Stop' }, { id: 'demo-cam-tailgate', name: 'Tailgating' },
            { id: 'demo-cam-smoke', name: 'Smoking' }
          ];
          return [];
        });
        setTimeout(function () { ok(res); }, 250);
      }
    };
  }

  // 表の横スクロールバーを画面下に常に表示する（表のスクロールと双方向に連動）
  function setupStickyHScroll() {
    var wrap = document.querySelector('#tenko .tk-tablewrap');
    var bar = document.getElementById('tk-hscroll');
    var inner = document.getElementById('tk-hscroll-inner');
    if (!wrap || !bar || !inner || bar.getAttribute('data-ready')) return;
    bar.setAttribute('data-ready', '1');
    function update() {
      var table = wrap.querySelector('table');
      var sw = table ? table.scrollWidth : wrap.scrollWidth;
      inner.style.width = sw + 'px';
      bar.hidden = sw <= wrap.clientWidth + 1;
      if (!bar.hidden) bar.scrollLeft = wrap.scrollLeft;
    }
    bar.addEventListener('scroll', function () {
      if (wrap.scrollLeft !== bar.scrollLeft) wrap.scrollLeft = bar.scrollLeft;
    });
    wrap.addEventListener('scroll', function () {
      if (bar.scrollLeft !== wrap.scrollLeft) bar.scrollLeft = wrap.scrollLeft;
    });
    window.addEventListener('resize', update);
    if (window.ResizeObserver) {
      var ro = new ResizeObserver(update);
      ro.observe(wrap);
      var t = wrap.querySelector('table'); if (t) ro.observe(t);
    }
    if (window.MutationObserver) {
      new MutationObserver(update).observe(wrap, { childList: true, subtree: true, characterData: true });
    }
    update();
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', setupStickyHScroll);
  else setupStickyHScroll();

  var isDemo = location.protocol === 'file:' || /[?&]demo=1\b/.test(location.search);
  if (isDemo) {
    document.addEventListener('DOMContentLoaded', function () {
      $('tk-demo').hidden = false;
      var app = geotab.addin.tenkoReport();
      var demoApi = makeDemoApi();
      var demoState = { getGroupFilter: function () { return []; } };
      app.initialize(demoApi, demoState, function () { app.focus(demoApi, demoState); });
    });
  }
})();
