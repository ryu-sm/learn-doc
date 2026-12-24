
@史 敏 お疲れ様です。
成果物情報の記入STSを確認しましたので、ご報告いたします。

現時点（19:50）で、未更新は Codeless の1件のみです。
Codeless の担当者には Mattermost のDMで連絡済みです。

状況に変化がありましたら、改めてご連絡いたします。



@史 敏 (日本智明創発ソフト株式会社)
追加のご報告です。朱 海虹さんも記入が完了しました。
これでメンションされた方は全員、更新済みとなります。





@nts02481
メンションされた方には全員催促の連絡をしました。現時点で朱 海虹さんのみ未記入で、マタモDMで連絡済みですが、まだ返信がありません（Wechatの連絡先は持っていません）。


@nts02481
メンションされた方のうち、現時点で未記入なのは朱 海虹さんのみです。マタモDMで連絡済みですが、まだ返信がありません（Wechatの連絡先は持っていません）。



select banner_full from v$version;

select version_full from product_component_version;

begin
  dbms_output.put_line(dbms_db_version.version || '.' || dbms_db_version.release);
end;





濱崎さん

お疲れ様です。
ご指摘いただいた点について、下記の通り対応いたしました。

・【工数】見積り.xlsx の「今回＝重複あり、前回＝重複なし」のケースを追加しました。
・「要員計画明細(全体金額)」「グループ別_サブグループ別」等の集計行・合計値について、重複した各行の工数および金額が漏れなく正しく合算されていることを確認するケースを追加しました。
・重複していない通常行の差分計算に影響がないことを、確認観点として明記しました。

あわせて、既存ケースの確認観点も見直し、修正しております。
お手数ですが、ご確認のほどよろしくお願いいたします。


A列の合計値が正しく計算・出力されること。





重複している行目キーが、両方の比較対象のいずれにも存在する
双方で重複している行目キーの値が一致する
双方で重複している行目キーの値が一致し、かつ重複している行目キーが比較対象の双方に存在する





■現行システムでは、見積ファイルの取込時に重複チェックを行っており、
　「SI投資～単価ランク」が同一の行が複数存在する場合はエラーとなります。
　しかし、要員計画を「人単位」で作成するチームでは、同じ単価の行が複数に分かれることがあります。
　また、見積ファイルに単価を直接入力するケースも多く、その場合も同一単価の行を複数登録できる必要があります。
　そのため今回の修正では、この重複チェックを廃止し、重複データを受け入れるように変更しました。
　本テストでは、重複データが正しく登録されること、および後続処理に影響がないことを確認します。







濱崎さん

ご質問の件、以下のとおり回答いたします。

**1. 空行はスキップしてDB登録しているか**

現行の仕様では、ファイルタイプによって動作が異なります。

- Nタイプ：空行が含まれているとエラーとなり、アップロードできません。
- Bタイプ：空行をスキップし、正常にアップロードされます。

**2. 前回の見積ファイルのみに空行がある場合、正しく突合せできるか**

現行では、空行を含むファイルをアップロードするとエラーが表示されます（別紙2のエラー表示をご参照ください）。

修正後のシステムでは、正しく突合せできます。空行を含むファイルと含まないファイルをそれぞれアップロードし、作成した要員計画を比較した結果、差分はなく、空行の影響を受けないことを確認しております（4.2をご参照ください）。

以上、よろしくお願いいたします。




## 1. 1つ目の問題について

現行方式では、空行を含むファイルのアップロード結果がファイルタイプによって異なります。

- **Nタイプ**：空行が含まれているとアップロードできません。
- **Bタイプ**：空行をスキップして正常にアップロードされます。

## 2. 2つ目の問題について

空行を含むファイルをアップロードすると、エラーが表示されます。
詳細は別紙2のエラー表示をご参照ください。

## 3. 修正後のシステムについて

空行を含むファイルと含まないファイルをそれぞれアップロードし、その後の処理結果を比較したところ、差分は一切なく、空行による影響は受けておりません。
詳細は4.2をご参照ください。


SELECT name, type, line, position, text
FROM   user_errors
WHERE  name IN ('YOUIN_KEIKAKU_SAKUSEI',
                'TYPE_MEIZENBU_REC', 'TYPE_MEIZENBU_ARRAY',
                'TYPE_SUMMARY_REC',  'TYPE_SUMMARY_ARRAY')
ORDER BY name, type, sequence;




ALTER TYPE TYPE_MEIZENBU_REC   COMPILE;
ALTER TYPE TYPE_MEIZENBU_ARRAY COMPILE;
ALTER TYPE TYPE_SUMMARY_REC    COMPILE;
ALTER TYPE TYPE_SUMMARY_ARRAY  COMPILE;
ALTER PACKAGE YOUIN_KEIKAKU_SAKUSEI COMPILE SPECIFICATION;
ALTER PACKAGE YOUIN_KEIKAKU_SAKUSEI COMPILE BODY;








-- ============================================================
-- 0. 型に属性を追加（末尾に追加。先に1回だけ実行）
-- ============================================================
ALTER TYPE TYPE_SUMMARY_REC
  ADD ATTRIBUTE (YOUIN_ID VARCHAR2(40 CHAR), CNT NUMBER) CASCADE;

-- 実行後、パッケージを再コンパイル
-- ALTER PACKAGE YOUIN_KEIKAKU_SAKUSEI COMPILE BODY;


-- ============================================================
-- 要員計画サマリ 今回SQL
-- 元のロジックのまま、★印の箇所のみ追加
--   ★ YOUIN_ID を出力
--   ★ CNT：GROUP_ID / SUB_GROUP_ID / SI_TOUSI / BUNRUI_L / BUNRUI_M /
--          BUNRUI_S / BUNRUI_SYB / PRICE_RANK が同じ組み合わせの件数
-- ============================================================
FUNCTION SUMMARY_SELECT_CNTN(p_id NUMBER) RETURN TYPE_SUMMARY_ARRAY
IS
    p_shutsuryoku_arr TYPE_SUMMARY_ARRAY := TYPE_SUMMARY_ARRAY();

    CURSOR c_summary IS
        SELECT
            A.SI_TOUSI         AS SI_TOUSI,
            A.BUNRUI_L         AS BUNRUI_L,
            A.BUNRUI_SYB       AS BUNRUI_SYB,
            B.KOUSUU_KBN       AS KOUSUU_KBN,
            B.YMD              AS YMD,
            SUM(B.KOUSUU_MM)   AS MM,
            A.YOUIN_ID         AS YOUIN_ID,      -- ★追加
            A.CNT              AS CNT            -- ★追加
        FROM
            (
                -- ★追加：DISTINCT 後の明細に対して件数を数える
                SELECT
                    D.*,
                    COUNT(*) OVER (
                        PARTITION BY
                            D.GROUP_ID,
                            D.SUB_GROUP_ID,
                            D.SI_TOUSI,
                            D.BUNRUI_L,
                            D.BUNRUI_M,
                            D.BUNRUI_S,
                            D.BUNRUI_SYB,
                            D.PRICE_RANK
                    ) AS CNT
                FROM
                    (
                        -- ↓ここから元の副問合せ（変更なし）
                        SELECT DISTINCT
                            YOUIN_KEIKAKU.YOUIN_ID,
                            YOUIN_KEIKAKU.MITUMORI_DATA_ID,
                            YOUIN_KEIKAKU.PROJECT_CODE,
                            YOUIN_KEIKAKU.GROUP_ID,
                            YOUIN_KEIKAKU.CREATE_TIME,
                            YOUIN_KEIKAKU.SI_TOUSI,
                            YOUIN_KEIKAKU.BUNRUI_L,
                            YOUIN_KEIKAKU.BUNRUI_M,
                            YOUIN_KEIKAKU.BUNRUI_S,
                            YOUIN_KEIKAKU.BUNRUI_SYB,
                            YOUIN_KEIKAKU.PRICE_RANK,
                            YOUIN_KEIKAKU.SUB_GROUP_ID,
                            YOUIN_KEIKAKU.MITUMORI_RECORDER,
                            YOUIN_KEIKAKU.KOUSUU_MD,
                            YOUIN_KEIKAKU."COMMENT"
                        FROM
                            YOUIN_KEIKAKU,
                            (
                                SELECT
                                    MAX(Y.MITUMORI_DATA_ID) AS MAX_MITUMORI_DATA_ID,
                                    Y.SUB_GROUP_ID,
                                    Y.GROUP_ID
                                FROM
                                    YOUIN_KEIKAKU Y,
                                    YOUIN_KEIKAKU_EXEC_LIST L
                                WHERE
                                        Y.MITUMORI_DATA_ID <= L.MITUMORI_ID_SELECTED
                                    AND L.ID = p_id
                                    AND Y.PROJECT_CODE = YOUIN_KEIKAKU_SAKUSEI.GET_PROJECT_CODE(p_id)
                                    AND Y.BUNRUI_SYB IN ('1', '4', '5')
                                GROUP BY
                                    SUB_GROUP_ID,
                                    GROUP_ID
                            ) MAXYOUIN,
                            GROUP_MASTER,
                            SUB_GROUP_MASTER
                        WHERE
                                YOUIN_KEIKAKU.MITUMORI_DATA_ID = MAXYOUIN.MAX_MITUMORI_DATA_ID
                            AND YOUIN_KEIKAKU.SUB_GROUP_ID     = MAXYOUIN.SUB_GROUP_ID
                            AND YOUIN_KEIKAKU.GROUP_ID         = MAXYOUIN.GROUP_ID
                            AND YOUIN_KEIKAKU.SUB_GROUP_ID     = SUB_GROUP_MASTER.SUB_GROUP_ID
                            AND YOUIN_KEIKAKU.GROUP_ID         = GROUP_MASTER.GROUP_ID
                            AND YOUIN_KEIKAKU.PROJECT_CODE     = YOUIN_KEIKAKU_SAKUSEI.GET_PROJECT_CODE(p_id)
                        -- ↑ここまで元の副問合せ
                    ) D
            ) A,
            YOUIN_KEIKAKU_SUB B
        WHERE
                A.YOUIN_ID = B.YOUIN_ID
            AND (
                    B.KOUSUU_KBN = '1'
                 OR (
                        B.KOUSUU_KBN = '2'
                    AND TO_NUMBER(B.YMD) >= TO_NUMBER(YOUIN_KEIKAKU_SAKUSEI.GET_PROJECT_START_END_DATE('START_DATE', p_id, 'NEW'))
                    AND TO_NUMBER(B.YMD) <= TO_NUMBER(YOUIN_KEIKAKU_SAKUSEI.GET_PROJECT_START_END_DATE('END_DATE',   p_id, 'NEW'))
                    )
                )
            AND A.BUNRUI_SYB IN ('1', '4', '5')
        GROUP BY
            A.SI_TOUSI,
            A.BUNRUI_L,
            A.BUNRUI_SYB,
            B.KOUSUU_KBN,
            B.YMD,
            A.YOUIN_ID,                          -- ★追加
            A.CNT                                -- ★追加
        ORDER BY
            A.SI_TOUSI   ASC,
            A.BUNRUI_L   ASC,
            A.BUNRUI_SYB ASC,
            B.KOUSUU_KBN ASC,
            B.YMD        ASC,
            A.YOUIN_ID   ASC;                    -- ★追加

    l_shutsuryoku_rec c_summary%ROWTYPE;
    l_count           INTEGER;
BEGIN
    l_count := 1;
    OPEN c_summary;
    LOOP
        FETCH c_summary INTO l_shutsuryoku_rec;
        EXIT WHEN c_summary%NOTFOUND;
        p_shutsuryoku_arr.EXTEND;
        p_shutsuryoku_arr(l_count) := TYPE_SUMMARY_REC(
            l_shutsuryoku_rec.SI_TOUSI,
            l_shutsuryoku_rec.BUNRUI_L,
            l_shutsuryoku_rec.BUNRUI_SYB,
            l_shutsuryoku_rec.KOUSUU_KBN,
            l_shutsuryoku_rec.YMD,
            l_shutsuryoku_rec.MM,
            l_shutsuryoku_rec.YOUIN_ID,          -- ★追加
            l_shutsuryoku_rec.CNT                -- ★追加
        );
        l_count := l_count + 1;
    END LOOP;
    CLOSE c_summary;
    RETURN p_shutsuryoku_arr;
END;



SELECT
    X.*,
    COUNT(*) OVER (
        PARTITION BY
            X.A_GROUP_ID,
            X.A_SUB_GROUP_ID,
            X.SI_TOUSI,
            X.BUNRUI_L,
            X.BUNRUI_M,
            X.BUNRUI_S,
            X.BUNRUI_SYB,
            X.PRICE_RANK
    ) AS CNT
FROM
    (
        SELECT DISTINCT
            YOUIN_KEIKAKU.YOUIN_ID,
            ...（原来的内容不变）
    ) X        -- ← 子查询最后的右括号后面加上别名 X



ALTER TYPE TYPE_MEIZENBU_ARRAY COMPILE;
ALTER PACKAGE YOUIN_KEIKAKU_SAKUSEI COMPILE BODY;



濵崎様

ご連絡いただき、ありがとうございます。

ご指摘いただいた「各ファイルで、最後の行に、No列が入力されていて他が空欄の時、エラー出ずその行はスルーされて登録されること」につきましては、以下のテストケースにて確認いたします。

・テストケース23
・テストケース26
・テストケース29

上記はそれぞれ各ファイルに対応しており、最終行の場合と同等の効果となるケースでございます。

確認が完了しましたら、改めてご報告いたします。
引き続きよろしくお願いいたします。




複数行のデータにエラーが存在する場合、修正前は「No.」列の順に優先して処理していたが、修正後は行の順に優先して処理する。


修正前と修正後で、同一のインプットファイルをアップロードして作成した要員計画の結果は一致している。




インプットファイルの最終3行については、「No.」列および「'SI/投資」列以外の列には値を入力しないこと。
インプットファイルの3行目に空行を挿入すること。





現行システムでは、No.列を使って最大有効行を判定しています。しかし、No.列は他システムから出力される際に数式で値が生成されていることがあります。このExcelファイルを一度開いて保存し直していないと、数式の計算結果が保存されないため、APEXで読み込んだときにNULLとして扱われます。

そのため今回の修正では、No.列ではなく他の必須項目を基準にして最大有効行を判定するように変更しました。