function showLinkedFormUrl() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const url = ss.getFormUrl(); // リンクされていればURLが返る
    Logger.log(url || "このスプレッドシートはフォームとリンクされていません");
  }
  
  function unlinkLinkedFormFromThisSpreadsheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
  
    // ① スプレッドシート全体に紐づくフォームURL（あれば取れる）
    let formUrl = ss.getFormUrl();
  
    // ② 取れない場合：各シートにフォームURLが付いてるケースもあるので走査
    if (!formUrl) {
      const sheets = ss.getSheets();
      for (const sh of sheets) {
        const u = sh.getFormUrl && sh.getFormUrl();
        if (u) { formUrl = u; break; }
      }
    }
  
    if (!formUrl) {
      throw new Error("このスプレッドシートからフォームURLが取得できません。既にリンク解除済みか、別ファイルがリンク先の可能性があります。");
    }
  
    // ③ フォーム側の回答先リンクを解除
    const form = FormApp.openByUrl(formUrl);
    form.removeDestination(); // ← これで解除 :contentReference[oaicite:2]{index=2}
  
    Logger.log("リンク解除しました: " + formUrl);
  }