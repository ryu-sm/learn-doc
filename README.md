
下面是按修改后的21条测试用例重新整理的「2. テスト範囲」。内容用日文写，可以直接贴回Excel。

| 大分類 | 中分類 | 確認内容 | ケース |
|---|---|---|---|
| 機能 | 修正内容確認（異常系） | 【工数】見積り.xlsx｜インプットファイルの最終データ行を「SI/投資」「大分類」「中分類」「区分」「単価ランク」の各列の内容を基準に設定した場合、アップロード処理が異常終了し、所定のエラーメッセージが表示されること。 | 1～5 |
| | 修正内容確認（異常系） | 【金額】見積り.xlsx｜インプットファイルの最終データ行を「SI/投資」「大分類」「中分類」「区分」の各列の内容を基準に設定した場合、アップロード処理が異常終了し、所定のエラーメッセージが表示されること。 | 6～9 |
| | 修正内容確認（異常系） | 見積り.xlsm｜インプットファイルの最終データ行を「SI/投資」「大分類」「中分類」「区分」「単価ランク」の各列の内容を基準に設定した場合、アップロード処理が異常終了し、所定のエラーメッセージが表示されること。 | 10～14 |
| | 修正内容確認（正常系）（No.列：全部あり） | 【工数】見積り.xlsx｜「No.」列を自由行数に設定した場合、アップロード処理が正常終了し、「要員計画」「要員計画SUB」テーブルに正しく登録されること。 | 15 |
| | 修正内容確認（正常系）（No.列：全部あり） | 【金額】見積り.xlsx｜（同上） | 16 |
| | 修正内容確認（正常系）（No.列：全部あり） | 見積り.xlsm｜（同上） | 17 |
| | 修正内容確認（正常系）（No.列：なし） | 【工数】見積り.xlsx｜「No.」列に何も設定しない場合、アップロード処理が正常終了し、「要員計画」「要員計画SUB」テーブルに正しく登録されること。 | 18 |
| | 修正内容確認（正常系）（No.列：なし） | 【金額】見積り.xlsx｜（同上） | 19 |
| | 修正内容確認（正常系）（No.列：なし） | 見積り.xlsm｜（同上） | 20 |
| | ノーデグレ確認 | 見積り.xlsm｜ダウンロードしたファイルをそのままアップロードした場合、アップロード处理が正常終了し、登録内容とアップロードファイルの内容が一致すること。 | 21 |

表下面的「異常系の期待結果」不用改。

**有两处我拿不准，建议你确认一下：**

- **异常系的预期结果可能是旧的。** 用例1～14的检查方法改成了"以某一列为基准判断最后一行"，但预期结果还是旧的「項目タイトル…が指定フォーマットと異なっています」报错。如果预期结果其实也变了（比如改成"正常终了"），那表里这三行和下面的「異常系の期待結果」都要一起改。
- **用例15的小分类没有写「全部ある」。** 它的检查方法和16、17一样，所以我先把它归到了「No.列：全部あり」这一组。

**注意：** 第10行（ノーデグレ確認）里的「処理」被误打成了「处理」，贴进去之前请改回「処理」。



解決案の概要：

コンテナでLibreOffice（画面がないモード）のBotを動かします。このBotがアップロードされたExcelを開いて、全部の数式をもう一回計算して、保存します。そのあと、APEXが保存したファイルを解析します。

1. ユーザーがAPEXの画面で見積Excelをアップロードします。取込Procedureが変換の関数excel_recalcを呼んで、元のファイルを変換タスクのテーブルに登録します。
2. LibreOfficeのコンテナはタスクのテーブルをずっと見ています。新しく登録されたファイルを取り出して、全部の数式をもう一回計算して保存します。そして、計算したあとのファイルを同じレコードに書いて戻します。
3. excel_recalcは計算したあとのファイルをもらって、Procedureに返します。そのあとapex_data_parserが解析して、今のチェックと登録の処理に進みます。

確認したいこと：

1. ライセンス
LibreOfficeはMPL 2.0というオープンソースのライセンスです。会社で使ってもいいかどうか、確認が必要です。
2. 性能
excel_recalcの処理を追加したら、どのくらい遅くなるか、まだ確認していません。



python -m pip install -U "openpyxl>=3.1"



https://docs.oracle.com/en/database/oracle/apex/24.1/aeapi/APEX_DATA_PARSER.html





select message_timestamp,
       page_view_id,
       message_level,
       message
  from apex_debug_messages
 where application_id = :APP_ID        -- 换成你的应用 ID
   and (message like '[TITLE%'
     or message like '[DATA%'
     or message like '[TITLE ERR%')
   and message_timestamp > systimestamp - interval '30' minute
 order by message_timestamp, id;






for i in 2 .. l_column_count loop
    DBMS_SQL.COLUMN_VALUE(c_emp_cursor, i, l_ymd_mm);
    apex_debug.message('[TITLE] sheet=%s line=%s col=%s l_ymd_mm=[%s] len=%s',
                       l_sheet_name, l_line_number, i, l_ymd_mm, length(l_ymd_mm));
    begin
        ...





l_ymd_mm := trim(l_ymd_mm);

if regexp_like(l_ymd_mm, '^\d+(\.\d+)?$') then
  -- Excel 日期序列号（例：46023 → 2026/01/01）
  l_ymd_date := date '1899-12-30' + trunc(to_number(l_ymd_mm));

elsif regexp_like(l_ymd_mm, '^[0-9]{4}年(1[0-2]|0?[1-9])月$') then
  -- 文本：2026年1月
  l_ymd_date := to_date(l_ymd_mm, 'YYYY"年"MM"月"');

elsif validate_conversion(l_ymd_mm as date, 'YYYY/MM/DD') = 1 then
  -- 文本：2026/1/1
  l_ymd_date := to_date(l_ymd_mm, 'YYYY/MM/DD');

else
  raise_application_error(-20000,
    'シート「'||l_sheet_name||'」のタイトル「'||l_ymd_mm||'」のフォーマットが不正です');
end if;

-- 标题只表示“月”的话，统一成当月 1 日
l_ymd_date := trunc(l_ymd_date, 'MM');




case when regexp_like(col001, '^\d+(\.\d+)?$')
     then date '1899-12-30' + to_number(col001)
     else to_date(col001, 'YYYY/MM/DD')
end




本日の課題対応を通じて、開発からテスト、エビデンス作成までの一連の開発プロセスについて、さらに理解を深めることができました。今後は、個人開発環境を積極的に活用し、業務フローやシステムの仕様を早期に把握できるよう努めていきたいと思います。




本日はテストケースとテストデータの作成を行いました。正常系だけでなく、異常系や境界値も考慮し、テスト観点に漏れがないよう意識しました。明日は開発環境への反映とテストを実施し、結果を丁寧に確認していきたいと思います。




select *
from MITUMORI_DATA_LIST
order by MITUMORI_DATA_ID desc
fetch first 5 rows only;


select *
from YOUIN_KEIKAKU
where MITUMORI_DATA_ID = <刚才的批次ID>
order by YOUIN_ID;








if l.col002 not in ('SI/投資', 'SI／投資') then
    raise_application_error(-20000,p_file_name||'のシート「'||w_sheet_name||'」の項目タイトル('||l.col002||')が指定フォーマットと異なっています。');
end if;





begin
    if l_ymd_mm is not null then

        -- 年月のフォーマット・妥当性チェック
        if not regexp_like(
            l_ymd_mm,
            '^[0-9]{4}年(1[0-2]|[1-9])月$'
        ) or validate_conversion(
            l_ymd_mm as date, 'YYYY"年"MM"月"'
        ) = 0 then
            raise value_error;
        end if;

        l_ymd_date := to_date(l_ymd_mm, 'YYYY"年"MM"月"');
        l_ymd := l_ymd || ',' || to_char(l_ymd_date, 'YYYYMMDD');

        if l_ymd is not null then
            l_y := l_y + 1;
        end if;
    else
        exit;
    end if;

exception
    when others then
        raise_application_error(
            -20000,
            'シート「要員計画明細(入力用)」のタイトル「'
            || l_ymd_mm || '」のフォーマットが不正です。'
        );
end;

apex_debug.info(
    'l_ymd_mm = [%s]',
    l_ymd_mm
);

apex_debug.info(
    'LENGTH = %s',
    length(l_ymd_mm)
);

apex_debug.info(
    'DUMP = %s',
    dump(l_ymd_mm, 1016)
);



            if l_fetch_rows_number = 1 then
                -- タイトル行：月情報を読み取り
                for i in 2 .. l_column_count loop
                    DBMS_SQL.COLUMN_VALUE(c_emp_cursor, i, l_ymd_mm);
                    -- セル内改行・タブ・スペース（全角含む）が含まれていればエラー
                    if regexp_like(l_ymd_mm, '[[:space:]　]') then
                        raise_application_error(-20000,
                            'シート「' || l_sheet_name || '」のタイトル「'
                            || replace(replace(l_ymd_mm, chr(13), '\r'), chr(10), '\n')
                            || '」に改行またはスペースが含まれています。');
                    end if;
                    begin
                        if l_ymd_mm is not null then
                            -- 年月のフォーマット・妥当性チェック
                            if not regexp_like(
                                l_ymd_mm,
                                '^[0-9]{4}年(1[0-2]|[1-9])月$'
                            ) or validate_conversion(
                                l_ymd_mm as date, 'YYYY"年"MM"月"'
                            ) = 0 then
                                raise value_error;
                            end if;
                            l_ymd_date := TO_DATE(l_ymd_mm, 'YYYY"年"MM"月"');
                            l_ymd := l_ymd || ',' || TO_CHAR(l_ymd_date, 'YYYYMMDD');
                            l_y := l_y + 1;
                        else
                            exit;
                        end if;
                    exception when others then
                        -- ★ 原文のメッセージ末尾に合わせてください
                        raise_application_error(-20000,
                            'シート「' || l_sheet_name || '」のタイトル「' || l_ymd_mm
                            || '」のフォーマットが正しくありません。');
                    end;
                    if (l_ymd_date < l_start_date1 or l_ymd_date > l_end_date1) then
                        -- ★ 原文のメッセージ末尾に合わせてください
                        raise_application_error(-20000,
                            p_l_file_name || 'のシート「' || l_sheet_name
                            || '」の入力年月が、プロジェクト期間（'
                            || TO_CHAR(l_start_date1, 'YYYY/MM') || '～'
                            || TO_CHAR(l_end_date1, 'YYYY/MM') || '）外です。');
                    end if;
                end loop;




raise_application_error(-20000, 'DEBUG row=' || l_fetch_rows_number || ' col=' || i || ' : ' || dump(l_ymd_mm));





raise_application_error(-20000, 'DEBUG row=' || l_fetch_rows_number
    || ' col=' || i
    || ' val=[' || l_ymd_mm || ']'
    || ' len=' || length(l_ymd_mm)
    || ' LF=' || instr(l_ymd_mm, chr(10))
    || ' CR=' || instr(l_ymd_mm, chr(13)));



select message_timestamp, message_level, message
from apex_debug_messages
where message_timestamp > systimestamp - interval '30' minute
  and (message like '%ORA-%' or message like '%DEBUG%')
order by message_timestamp desc;


-- 过程开头的 begin 之后
apex_debug.error('MYLOG 开始: file=%s', p_l_file_name);

-- for i in 2 .. l_column_count loop 之前
apex_debug.error('MYLOG 标题行: row=%s cols=%s', l_fetch_rows_number, l_column_count);

-- 第 314 行 COLUMN_VALUE 之后
apex_debug.error('MYLOG col=%s val=[%s] len=%s LF=%s',
    i, l_ymd_mm, length(l_ymd_mm), instr(l_ymd_mm, chr(10)));



select message_timestamp, message
from apex_debug_messages
where message like 'MYLOG%'
  and message_timestamp > systimestamp - interval '30' minute
order by id;

本日はコード修正を完了しました。今後は修正内容だけでなく、既存機能への影響も考慮し、正常系・異常系を含めたテストケースを作成していきたいと思います。



正常系	○		見積登録・参照	【工数】見積り.xlsx	アップロード処理正常終了すること（全角スラッシュ）	"・インプットファイルのタイトルを下記のように設定する
「SI／投資」（全角スラッシュ）、「単価ランク」、「見積り根拠工数」、「yyyy年mm月」"	"・アップロード処理が正常終了すること
・「要員計画」と「要員計画SUB」テーブルに正しく登録されること"
正常系	○		見積登録・参照	【金額】見積り.xlsx	アップロード処理正常終了すること（全角スラッシュ）	"・インプットファイルのタイトルを下記のように設定する
「SI／投資」（全角スラッシュ）、「yyyy年mm月」"	"・アップロード処理が正常終了すること
・「要員計画」と「要員計画SUB」テーブルに正しく登録されること"
正常系	○		見積登録・参照	見積り.xlsm	アップロード処理正常終了すること（全角スラッシュ）	"・インプットファイルのタイトルを下記のように設定する
「SI／投資」（全角スラッシュ）、「単価ランク」、「見積り根拠工数」、「yyyy年mm月」"	"・アップロード処理が正常終了すること
・「要員計画」と「要員計画SUB」テーブルに正しく登録されること"
異常系	○		見積登録・参照	【工数】見積り.xlsx	SI/投資（スラッシュ以外）	インプットファイルのタイトルが「SI-投資」（スラッシュ以外の区切り文字）	"・アップロード処理異常終了、エラーメッセージ：
（ファイル名）のシート（シート名）の項目タイトル（タイトル名）が指定フォーマットと異なっています。"
異常系	○		見積登録・参照	【金額】見積り.xlsx	SI/投資（スラッシュ以外）	インプットファイルのタイトルが「SI-投資」（スラッシュ以外の区切り文字）	"・アップロード処理異常終了、エラーメッセージ：
（ファイル名）のシート（シート名）の項目タイトル（タイトル名）が指定フォーマットと異なっています。"
異常系	○		見積登録・参照	見積り.xlsm	SI/投資（スラッシュ以外）	インプットファイルのタイトルが「SI-投資」（スラッシュ以外の区切り文字）	"・アップロード処理異常終了、エラーメッセージ：
（ファイル名）のシート（シート名）の項目タイトル（タイトル名）が指定フォーマットと異なっています。"



# テスト方針

SHODEVCP-38634 - [No.6][見積登録・参照]見積登録の項目タイトルのフォーマットチェックについて

## 1. テスト概要

### 目的

■No.6：見積り登録時に、項目タイトル（ヘッダー）の書式が異なるというエラーが頻発している。
　　　　原因はセル値の改行コードの違いである。現行仕様ではCR+LFのみチェックOKとしているが、
　　　　ツール等で作成したファイルでは改行コードがLFとなる場合がある。
　　　　そのため、ユーザーがファイルを修正して再アップロードする手間が発生している。
　　　　改善するため、項目タイトルのフォーマットチェックを見直す。
　　　　また、「SI/投資」の項目タイトルについては、半角スラッシュ「SI/投資」と
　　　　全角スラッシュ「SI／投資」の両方を許容する。
　　　　（関連：SHODEVCP-32846 要員計画SI投資サマリDB取得失敗エラー）

### 対象機能

・見積登録・参照（見積りファイルアップロード処理）

### 対象ファイル・項目タイトル

| 項目タイトル | 指定フォーマット | 【工数】見積り.xlsx | 【金額】見積り.xlsx | 見積り.xlsm |
|--------------|------------------|:---:|:---:|:---:|
| SI/投資 | SI/投資（半角スラッシュ）<br>SI／投資（全角スラッシュ） | ○ | ○ | ○ |
| 単価ランク | 単価ランク | ○ | - | ○ |
| 見積り根拠工数 | 見積り根拠工数 | ○ | - | ○ |
| 日付項目 | yyyy年mm月 | ○ | ○ | ○ |

## 2. テスト範囲

| 大分類 | 中分類 | 対象ファイル | 確認内容 | ケース |
|--------|--------|--------------|----------|--------|
| 機能 | 修正内容確認（異常系） | 【工数】見積り.xlsx | 項目タイトル（SI/投資、単価ランク、見積り根拠工数、日付項目）に改行コードが含まれる場合、アップロード処理が異常終了し、所定のエラーメッセージが表示されること | 1～4 |
| 機能 | 修正内容確認（異常系） | 【金額】見積り.xlsx | 項目タイトル（SI/投資、日付項目）に改行コードが含まれる場合、アップロード処理が異常終了し、所定のエラーメッセージが表示されること | 5～6 |
| 機能 | 修正内容確認（異常系） | 見積り.xlsm | 項目タイトル（SI/投資、単価ランク、見積り根拠工数、日付項目）に改行コードが含まれる場合、アップロード処理が異常終了し、所定のエラーメッセージが表示されること | 7～10 |
| 機能 | 修正内容確認（正常系） | 【工数】見積り.xlsx | 項目タイトルを指定フォーマット（半角スラッシュ）で設定した場合、アップロード処理が正常終了し、「要員計画」「要員計画SUB」テーブルに正しく登録されること | 11 |
| 機能 | 修正内容確認（正常系） | 【金額】見積り.xlsx | 項目タイトルを指定フォーマット（半角スラッシュ）で設定した場合、アップロード処理が正常終了し、「要員計画」「要員計画SUB」テーブルに正しく登録されること | 12 |
| 機能 | 修正内容確認（正常系） | 見積り.xlsm | 項目タイトルを指定フォーマット（半角スラッシュ）で設定した場合、アップロード処理が正常終了し、「要員計画」「要員計画SUB」テーブルに正しく登録されること | 13 |
| 機能 | 修正内容確認（正常系） | 【工数】見積り.xlsx | 項目タイトル「SI／投資」（全角スラッシュ）で設定した場合、アップロード処理が正常終了し、「要員計画」「要員計画SUB」テーブルに正しく登録されること | 15 |
| 機能 | 修正内容確認（正常系） | 【金額】見積り.xlsx | 項目タイトル「SI／投資」（全角スラッシュ）で設定した場合、アップロード処理が正常終了し、「要員計画」「要員計画SUB」テーブルに正しく登録されること | 16 |
| 機能 | 修正内容確認（正常系） | 見積り.xlsm | 項目タイトル「SI／投資」（全角スラッシュ）で設定した場合、アップロード処理が正常終了し、「要員計画」「要員計画SUB」テーブルに正しく登録されること | 17 |
| 機能 | 修正内容確認（異常系） | 【工数】見積り.xlsx<br>【金額】見積り.xlsx<br>見積り.xlsm | 項目タイトル「SI/投資」の区切り文字がスラッシュ以外（例：「SI-投資」）の場合、アップロード処理が異常終了し、所定のエラーメッセージが表示されること | 18～20 |
| 機能 | ノーデグレ確認 | 見積り.xlsm | ダウンロードしたファイルをそのままアップロードした場合、アップロード処理が正常終了し、登録内容とアップロードファイルの内容が一致すること | 14 |

### 異常系の期待結果

・アップロード処理が異常終了すること
・以下のエラーメッセージが表示されること
　「（ファイル名）のシート（シート名）の項目タイトル（タイトル名）が指定フォーマットと異なっています。」

## 3. テスト環境

| 環境 | 実施有無 |
|------|:---:|
| 個人環境 | ○ |
| 開発環境 | - |

## 4. 評価基準

| 項目 | 基準 |
|------|------|
| 成功条件 | 全テストケースが期待結果を満たすこと |
| 判定基準 | 改修内容が予定どおりであり、改修以外の機能に影響がなく、改修前後で結果が一致すること |






