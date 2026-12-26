// 既存の夜フォームに総歩数を追加する（再実行しても重複させない）
function addEveningSteps() {
  // 初回設定で保存したフォームIDを読み込み、既存の夜フォームを開く。
  const properties = PropertiesService.getScriptProperties();
  const id = properties.getProperty('EVENING_ID');
  if (!id) throw new Error('夜フォームIDが設定されていません');
  const form = FormApp.openById(id);
  // 誤ったフォームを編集しないよう、タイトルと回答保存先を照合する。
  const sid = properties.getProperty('SHEET_ID');
  if (!sid || form.getDestinationId() !== sid || form.getTitle() !== '心身セルフログ｜夜') {
    throw new Error('夜フォームまたは保存先が一致しません');
  }
  // 項目名で検索し、再実行時にも新しい質問を重複作成しない。
  const title = '総歩数（歩）';
  const existing = form.getItems().filter(i => i.getTitle() === title);
  if (existing.length > 1) throw new Error('歩数項目が重複しています');
  // 0を含む整数のみ許可する。カンマや単位の入力は不要。
  const validation = FormApp.createTextValidation().requireTextMatchesPattern('^[0-9]+$').setHelpText('0以上の整数を半角数字で入力してください（カンマなし）。').build();
  // 既存項目があれば使い回し、なければ新規追加する。
  const item = existing.length ? existing[0].asTextItem() : form.addTextItem().setTitle(title);
  // 未入力は0歩ではないため、必須項目にはしない。
  item.setHelpText('Huawei Healthなどで今日の合計歩数を確認。例：8000（不明なら空欄でOK）').setValidation(validation).setRequired(false);
  console.log('夜フォームの総歩数項目: '+item.getTitle());
}
