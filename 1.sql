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