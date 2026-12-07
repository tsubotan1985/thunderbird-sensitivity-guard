# Sensitivity Label Guard

Thunderbird で、送信前に Microsoft Purview の秘密度ラベルを確認し、組織の送信ポリシーに合わないメールを止めるアドオンです。

[English](README.md) | **日本語**

## 作った理由

Thunderbird には秘密度ラベルの機能がありません。
公式のアドオン置き場にも `MSIP_Labels` ヘッダを扱うアドオンはありません。

そのため、ラベル必須の運用をしているテナントでは、送信してから結果を知ることになります。
メールは送信済みに見え、あとから Message Blocked の通知が届きます。

このアドオンは、その判定を送信ボタンの手前に移します。

## 判定する内容

- **宛先** を、組織内と組織外に分けます。
  組織のドメインは設定で指定し、サブドメインも含めます。
- **添付** のラベルを読みます。
  対象は docx、xlsx、pptx などの Office 形式と PDF です。
  読むのはメタデータだけで、復号はしません。
- **メール本文** に付いている `MSIP_Labels` ヘッダも読みます。

初期設定では、次の場合に送信を止めます。

- 添付または本文に秘、極秘が付いている。
- Office または PDF の添付にラベルが無い。
- 社外秘の添付を組織外の宛先に送る。
- Office または PDF のラベルを読めない。
- 旧形式の doc、xls、ppt を添付している。

ルールは設定画面で個別に切り替えられます。
止める代わりに警告だけにすることもできます。

## やらないこと

- ラベルの付与、暗号化、復号はしません。
  読むだけです。
- サーバ側の DLP は回避できません。
  Exchange がブロックすれば、これまで通り Message Blocked が返ります。
  報告画面にもその旨を書いてあります。
- Purview で暗号化された rpmsg 形式のメールは扱えません。
  Thunderbird 自身が開けない形式です。
- Microsoft、Mozilla、所属先のいずれとも関係のない個人の成果物です。
  既定のドメインは例です。
  自分の組織のものに変えてください。

## インストール

1. XPI を用意します。
   ビルド方法は下の節を見てください。
2. Thunderbird の「アドオンとテーマ」を開き、歯車メニューから「ファイルからアドオンをインストール」を選びます。
3. XPI を指定します。
   署名の無い XPI を常用するには、設定エディタで `xpinstall.signatures.required` を `false` にします。
   一時的な確認なら `about:debugging` から読み込めます。

## 設定

「アドオンとテーマ」から Sensitivity Label Guard の設定を開きます。

- **組織のドメイン** を1行に1つ書きます。
  `example.go.jp` は `sub.example.go.jp` にも一致します。
- **ルール** は上の5項目と、組織外の宛先への警告です。
  それぞれオンとオフを切り替えます。
- **ラベル名の対応表** は任意の JSON です。
  `{"Project Falcon": "secret"}` のように書きます。
  値は `secret`、`confidential`、`internal`、`general` のいずれかです。
  表が空のときは、極秘、社外秘、秘、一般と、その英語表記、および `C1`、`C2`、`C3` の語から推定します。

作成ウィンドウのツールバーにあるボタンで、送信を止めずに同じ判定だけを見ることもできます。

## ラベルの読み方

| 場所 | 保存先 | 形式 |
| --- | --- | --- |
| Office | `docProps/custom.xml` | `MSIP_Label_<GUID>_Name` の `vt:lpwstr` |
| PDF | 情報辞書と XMP | 文字列、16進文字列、属性、名前空間付き要素 |
| メール | ヘッダ | `MSIP_Labels: MSIP_Label_<GUID>_Enabled=true; …_Name=…;` |

`_Enabled=false` はラベル無しとして扱います。
どの区分にも当てはまらないラベル名は「判定不能」として警告だけを出します。

## 確認したこと

- 単体テスト 51 件が通っています。
  実行は `node test/run-tests.mjs` です。
  保存方式の異なる ZIP の読み出し、Office のラベル、PDF の4種類の保存形式、ヘッダの解釈、宛先の分類、判定の全分岐を確認しています。
- 実在のファイルで確認しました。
  Office から書き出した PDF は XMP の `C1-General` を読み、一般と判定しました。
  ラベル名が `C1` だけの PPTX も一般と判定しました。
  ラベルの無い PDF はラベル無しと判定しました。
- Thunderbird 161 に同梱のスキーマで API を確認しました。
  `MSIP_Labels` はカスタムヘッダとして許可され、`onBeforeSend` は `{ cancel: true }` を返せて、`compose.getAttachmentFile()` が存在します。

確認していないことは2つあります。
実際の作成ウィンドウで送信が止まるかは、まだ試していません。
クライアントが書いた `MSIP_Labels` ヘッダを Exchange が受理するかも未確認です。
この版はヘッダを書きません。
最初の送信は試験として扱ってください。

## ビルド

```bash
./build.sh
node test/run-tests.mjs
```

生成物は `dist/sensitivity-label-guard-<version>.xpi` です。

## ライセンス

MIT です。
[LICENSE](LICENSE) を見てください。
