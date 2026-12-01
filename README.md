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