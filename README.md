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










