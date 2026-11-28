// 得点表アプリ（サーバー側のプログラム）

const express = require("express");
const path = require("path");
const fs = require("fs");
const crypto = require("crypto");
const dayjs = require("dayjs");
const XlsxPopulate = require("xlsx-populate");

const app = express();
const PORT = process.env.PORT || 3000;

// Pugの設定（viewsフォルダのindex.pugを使う）
app.set("view engine", "pug");
app.set("views", path.join(__dirname, "views"));

// フォームから送られたデータを受け取る設定
app.use(express.urlencoded({ extended: false }));

// 得点データを入れる配列（サーバーを再起動すると消える）
let scores = [];

// CSRF対策用のトークンを作る関数
function makeToken() {
  return crypto.randomBytes(16).toString("hex");
}

// トークンの確認（フォームの値とCookieの値が同じか）
function checkToken(req) {
  const cookieToken = parseCookies(req).csrfToken;
  const formToken = req.body.token;
  return cookieToken && formToken && cookieToken === formToken;
}

// Cookieを読み取る関数
function parseCookies(req) {
  const cookies = {};
  const header = req.headers.cookie || "";
  header.split(";").forEach(function (part) {
    const pair = part.trim().split("=");
    if (pair.length === 2) {
      cookies[pair[0]] = pair[1];
    }
  });
  return cookies;
}

// トップページ：入力フォームと得点表を表示する
app.get("/", function (req, res) {
  const token = makeToken();

  // トークンをCookieに入れる（有効期限は1時間）
  res.cookie("csrfToken", token, {
    httpOnly: true,
    expires: dayjs().add(1, "hour").toDate(),
  });

  // 合計と平均を計算する（四則演算）
  let total = 0;
  for (let i = 0; i < scores.length; i++) {
    total = total + scores[i].score;
  }
  let average = 0;
  if (scores.length > 0) {
    average = Math.round((total / scores.length) * 10) / 10;
  }

  res.render("index", {
    scores: scores,
    total: total,
    average: average,
    token: token,
    error: "",
  });
});

// 追加ボタン：名前と得点を受け取って配列に入れる
app.post("/add", function (req, res) {
  // CSRF対策：トークンが合わない場合は受け付けない
  if (!checkToken(req)) {
    return res.status(403).send("不正な送信です");
  }

  const name = (req.body.name || "").trim();
  const score = Number(req.body.score);

  // 入力チェック（名前が空、得点が0〜100の数字でない場合はエラー）
  if (name === "" || name.length > 20) {
    return showError(res, req, "名前は1〜20文字で入力してください");
  }
  if (isNaN(score) || score < 0 || score > 100) {
    return showError(res, req, "得点は0〜100の数字で入力してください");
  }

  // 日付をDayjsで作って、データに追加する
  scores.push({
    name: name,
    score: score,
    date: dayjs().format("YYYY/MM/DD HH:mm"),
  });

  res.redirect("/");
});

// エラーのとき、メッセージ付きでトップページを表示する関数
function showError(res, req, message) {
  const token = parseCookies(req).csrfToken || makeToken();
  let total = 0;
  for (let i = 0; i < scores.length; i++) {
    total = total + scores[i].score;
  }
  let average = 0;
  if (scores.length > 0) {
    average = Math.round((total / scores.length) * 10) / 10;
  }
  res.render("index", {
    scores: scores,
    total: total,
    average: average,
    token: token,
    error: message,
  });
}

// Excelダウンロードボタン：サーバーでExcelファイルを作って送る
app.post("/excel", async function (req, res) {
  // CSRF対策
  if (!checkToken(req)) {
    return res.status(403).send("不正な送信です");
  }
  if (scores.length === 0) {
    return res.redirect("/");
  }

  try {
    // 空のExcelファイルを作る
    const workbook = await XlsxPopulate.fromBlankAsync();
    const sheet = workbook.sheet(0);
    sheet.name("得点表");

    // 見出しを書く
    sheet.cell("A1").value("名前");
    sheet.cell("B1").value("得点");
    sheet.cell("C1").value("登録日時");

    // 見出しを太字にする
    sheet.cell("A1").style("bold", true);
    sheet.cell("B1").style("bold", true);
    sheet.cell("C1").style("bold", true);

    // 列の幅を広げる
    sheet.column("A").width(20);
    sheet.column("B").width(10);
    sheet.column("C").width(20);

    // データを2行目から書く
    for (let i = 0; i < scores.length; i++) {
      const row = i + 2;
      sheet.cell("A" + row).value(scores[i].name);
      sheet.cell("B" + row).value(scores[i].score);
      sheet.cell("C" + row).value(scores[i].date);
    }

    // 平均の行を最後に書く
    const lastRow = scores.length + 3;
    let total = 0;
    for (let i = 0; i < scores.length; i++) {
      total = total + scores[i].score;
    }
    const average = Math.round((total / scores.length) * 10) / 10;
    sheet.cell("A" + lastRow).value("平均");
    sheet.cell("A" + lastRow).style("bold", true);
    sheet.cell("B" + lastRow).value(average);

    // ファイルに保存してからダウンロードさせる
    const filePath = path.join(__dirname, "score.xlsx");
    await workbook.toFileAsync(filePath);

    res.download(filePath, "score.xlsx", function () {
      // 送り終わったらファイルを消す
      fs.unlink(filePath, function () {});
    });
  } catch (err) {
    console.error(err);
    res.status(500).send("Excelファイルの作成に失敗しました");
  }
});

// サーバーを起動する
app.listen(PORT, function () {
  console.log("Server started: http://localhost:" + PORT);
});
