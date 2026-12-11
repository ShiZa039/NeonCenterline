# Строки интерфейса плагина: ключ -> (русский, английский).
# {0}, {1}... — подстановки (функция LF в NeonUI). \n — перенос строки.
# Новый язык: добавить колонку здесь и ветку в gen_lang.py.
STRINGS = {
    'app_title':     ('NeonCenterline', 'NeonCenterline'),
    'center_title':  ('Центральная линия', 'Centerline'),
    'center_title_mode': ('Центральная линия — {0}', 'Centerline — {0}'),
    'mode_mono':     ('Моно', 'Mono'),
    'mode_script':   ('Курсив', 'Script'),
    'script_beta':   ('\n\n⚠ Режим «Курсив» в разработке и работает нестабильно: на стыках букв возможны изломы и лишние куски. Проверьте линии перед резкой.',
                      '\n\n⚠ Script mode is a work in progress and not stable yet: kinks and stray pieces may appear at letter joints. Check the lines before cutting.'),
    'err_nodoc':     ('Нет открытого документа.', 'No document is open.'),
    'err_nosel':     ('Выделите контуры букв.', 'Select the letter outlines.'),
    'err_noclosed':  ('В выделении нет замкнутых контуров.', 'The selection contains no closed outlines.'),
    'err_fail':      ('Ошибка: {0}', 'Error: {0}'),
    'err_nomodule':  ('Модуль «{0}» не найден в проекте плагина. Переустановите плагин.',
                      'Module "{0}" was not found in the plugin project. Please reinstall the plugin.'),
    'done':          ('Готово ({0}, фреза {1} мм): объектов {2}, линий создано {3}.\nВремя {4} с (расчёт {5} с).',
                      'Done ({0}, cutter {1} mm): {2} objects, {3} lines created.\nTime {4} s (computing {5} s).'),
    'warn_thin':     ('Фреза велика для этих букв: штрих ≈ {0} мм, а концы линий отступают от края на {1} мм — линии укорочены, пропало целиком: {2}.\n'
                      'Для мелкого текста и гравировки в окне перед расчётом задайте диаметр фрезы = диаметр гравера или «Отступ конца линии от края» 0–0,3 мм.',
                      'The cutter is too large for these letters: the stroke is ≈ {0} mm, but line ends stay {1} mm from the edge — lines are shortened, dropped entirely: {2}.\n'
                      'For small text and engraving, in the window before the run set the cutter diameter to the engraver diameter, or "Line end inset from the edge" to 0–0.3 mm.'),
    'prompt_tool':   ('Диаметр фрезы / рассеивателя, мм:\n(конец линии ставится на D/2 от края контура)',
                      'Cutter / diffuser diameter, mm:\n(a free line end is placed D/2 from the outline edge)'),
    'bad_tool':      ('Неверный диаметр.', 'Invalid diameter.'),
    'settings_title':('Настройки', 'Settings'),
    'lbl_tool':      ('Диаметр фрезы, мм:', 'Cutter diameter, mm:'),
    'lbl_tool_hint': ('Свободный конец линии ставится на D/2 от края контура.',
                      'A free line end is placed D/2 from the outline edge.'),
    'chk_ask':       ('Спрашивать параметры при каждом запуске', 'Ask for the parameters on every run'),
    'lbl_lang':      ('Язык интерфейса:', 'Interface language:'),
    'lang_auto':     ('Авто (как в Windows)', 'Auto (as Windows)'),
    'lang_ru':       ('Русский', 'Русский'),
    'lang_en':       ('English', 'English'),
    'chk_upd':       ('Проверять обновления раз в день', 'Check for updates once a day'),
    'lbl_version':   ('Версия {0}', 'Version {0}'),
    'btn_ok':        ('OK', 'OK'),
    'btn_cancel':    ('Отмена', 'Cancel'),
    'btn_update':    ('Проверить обновления', 'Check for updates'),
    'btn_about':     ('О программе', 'About'),
    'lang_changed':  ('Язык будет применён к сообщениям сразу, к окну настроек — при следующем открытии.',
                      'The language applies to messages right away and to this window next time it opens.'),
    'upd_none':      ('У вас последняя версия ({0}).', 'You have the latest version ({0}).'),
    'upd_found':     ('Доступна новая версия {0} (у вас {1}).\n\nЧто нового:\n{2}\n\nСкачать и установить? '
                      'Новая версия заработает после перезапуска CorelDRAW.',
                      'A new version {0} is available (you have {1}).\n\nWhat\'s new:\n{2}\n\nDownload and install? '
                      'The new version will start working after CorelDRAW is restarted.'),
    'upd_ready':     ('Обновление {0} скачано. Оно установится автоматически, когда вы закроете CorelDRAW.',
                      'Update {0} has been downloaded. It will be installed automatically when you close CorelDRAW.'),
    'upd_pending':   ('Обновление {0} уже скачано и установится после закрытия CorelDRAW.',
                      'Update {0} is already downloaded and will be installed when CorelDRAW is closed.'),
    'upd_err':       ('Не удалось проверить обновления: {0}', 'Could not check for updates: {0}'),
    'upd_bad':       ('Скачанный файл обновления не подошёл: {0}. Обновление отменено — новую версию можно поставить из архива с GitHub (install.cmd).',
                      'The downloaded update did not pass the check: {0}. The update was cancelled — you can install the new version from the archive on GitHub (install.cmd).'),
    'upd_why_type':  ('это не файл плагина (сеть подменила или оборвала загрузку)', 'it is not a plugin file (the network replaced or cut the download)'),
    'upd_why_sum':   ('контрольная сумма не совпала (ждали {0}…, пришло {1}…)', 'checksum mismatch (expected {0}…, got {1}…)'),
    'upd_why_nohash':('не удалось посчитать контрольную сумму (certutil и PowerShell недоступны)', 'could not compute the checksum (certutil and PowerShell are unavailable)'),
    'upd_nourl':     ('Адрес обновлений не настроен.', 'The update address is not configured.'),
    'upd_nogms':     ('Не найден файл плагина (.gms) для замены.', 'The plugin file (.gms) to replace was not found.'),
    'about':         ('NeonCenterline {0}\n\nЦентральная линия по контурам букв для фрезеровки канала под гибкий неон. '
                      'Кнопки: «Моно» — для моноширинных (неоновых) шрифтов, «Курсив» — для рукописных.\n\n'
                      '© 2026 SAB:CORE. Бесплатно для любого использования, в том числе коммерческого. '
                      'Продажа и перепаковка плагина запрещены (см. LICENSE).',
                      'NeonCenterline {0}\n\nCenterline from letter outlines for milling flex-neon channels. '
                      'Buttons: "Mono" for monoline (neon) fonts, "Script" for handwritten fonts.\n\n'
                      '© 2026 SAB:CORE. Free for any use, including commercial. '
                      'Selling or repackaging the plugin is prohibited (see LICENSE).'),
    'about_donate':  ('\n\nПлагин бесплатный. Если он вам помогает — можно поблагодарить автора. Открыть страницу?',
                      '\n\nThe plugin is free. If it helps you, you can support the author. Open the page?'),
    'addon_done':    ('Панель инструментов скопирована в\n{0}\n\nПолностью перезапустите CorelDRAW: панель «Неон» перестроится сама при запуске, при открытии документа или при первой команде плагина. '
                      'Если панели не видно: Окно > Панели инструментов > «Неон (NeonCenterline)».',
                      'The toolbar is copied to\n{0}\n\nFully restart CorelDRAW: the "Neon" toolbar rebuilds itself at start, when a document opens or at the first plugin command. '
                      'If the toolbar is not visible: Window > Toolbars > "Неон (NeonCenterline)".'),
    'addon_fail':    ('Файлы панели не скопировались в\n{0}\n\n{1}\n\nЗапустите макрос NeonCenterline.NeonAddon.InstallToolbar ещё раз и подтвердите запрос прав администратора '
                      'или закройте CorelDRAW и скопируйте туда вручную папку addon\\NeonCenterline из архива плагина.',
                      'The toolbar files were not copied to\n{0}\n\n{1}\n\nRun the macro NeonCenterline.NeonAddon.InstallToolbar again and confirm the administrator prompt, '
                      'or close CorelDRAW and copy the addon\\NeonCenterline folder from the plugin archive there by hand.'),
    'addon_nolog':   ('Копирование не запустилось: возможно, запрос прав администратора был отклонён.',
                      'The copy did not start: the administrator prompt may have been declined.'),
    'err_nosel_any': ('Ничего не выделено.', 'Nothing is selected.'),
    'len_title':     ('Длина контуров и линий', 'Length of outlines and lines'),
    'len_contours':  ('Контуры (резка): объектов {0}, контуров {1}\nОбщая длина: {2}',
                      'Outlines (cutting): {0} objects, {1} paths\nTotal length: {2}'),
    'len_neon':      ('Центральные линии (неон): кусков {0}\nОбщая длина: {1}\nСамый длинный кусок: {2}',
                      'Centerlines (neon): {0} pieces\nTotal length: {1}\nLongest piece: {2}'),
    'len_none':      ('В выделении нет кривых, длину которых можно посчитать.', 'The selection has no curves to measure.'),
    'rep_undo':      ('ОК — оставить. Отмена — отменить всё сделанное (как Ctrl+Z).', 'OK keeps the result. Cancel undoes all of it (like Ctrl+Z).'),
    'rep_undo_fail': ('Отменить не получилось — нажмите Ctrl+Z.', 'Could not undo — press Ctrl+Z.'),
    'rep_kept':      ('Оригиналы оставлены: результат — копиями поверх них.', 'Originals kept: the result is copies on top of them.'),
    'chk_keep':      ('Оставить оригинал (результат — копией поверх)', 'Keep the original (the result is a copy on top)'),
    'lbl_keep_orig': ('Оставлять оригинал:', 'Keep the original:'),
    'chk_keep_clean':('очистка', 'clean'),
    'chk_keep_split':('разбивка', 'split'),
    'chk_keep_simp': ('упрощение', 'simplify'),
    'prog_start':    ('Подготовка…', 'Preparing…'),
    'prog_step':     ('{0}: {1} из {2}', '{0}: {1} of {2}'),
    'prog_time':     ('Идёт работа: {0} с', 'Working: {0} s'),
    'prog_read':     ('Чтение контуров', 'Reading outlines'),
    'prog_core':     ('Центральные линии, группы букв', 'Centerlines, letter groups'),
    'prog_emit':     ('Построение линий', 'Drawing the lines'),
    'prog_objects':  ('Объекты', 'Objects'),
    'prog_compare':  ('Сравнение форм', 'Comparing shapes'),
    'prog_nest_geo': ('Контуры деталей ({0})', 'Part outlines ({0})'),
    'prog_nest_pack':('Раскладка, вариант {0} из {1}', 'Nesting, variant {0} of {1}'),
    'prog_nest_place':('Детали на листы ({0})', 'Parts onto sheets ({0})'),
    'prog_count':    ('{0}: {1}', '{0}: {1}'),
    'prog_measure':  ('Измерение', 'Measuring'),
    'prog_find':     ('Поиск центральных линий', 'Looking for centerlines'),
    'prog_cuts':     ('Резы', 'Cuts'),
    'prog_collect':  ('Сбор объектов', 'Collecting objects'),
    'prog_groups':   ('Группы', 'Groups'),
    'prog_cutfit':   ('Подгонка под кратность', 'Fitting to the cut step'),
    'sel_none':      ('На странице нет центральных линий плагина.', 'There are no plugin centerlines on this page.'),
    'unit_mm':       ('мм', 'mm'),
    'unit_m':        ('м', 'm'),
    'cut_title':     ('Кратность реза', 'Cut step'),
    'cut_nostep':    ('Кратность реза не задана (Настройки).', 'The cut step is not set (Settings).'),
    'cut_report':    ('Подгонка под рез {0} мм: укорочено кусков {1} (срезано всего {2} мм), уже кратны {3}, не подогнано {4} (замкнутые, без свободных концов или короче шага).',
                      'Fit to cut step {0} mm: {1} pieces shortened ({2} mm removed in total), {3} already fit, {4} not fitted (closed, no free ends, or shorter than one step).'),
    'cut_sum_classic': ('Неон кратно резу {0} мм: {1} мм, остатки (не заполнится неоном) {2} мм',
                        'Neon in cut steps of {0} mm: {1} mm, remainders (not filled by neon) {2} mm'),
    'cut_sum_neon2': ('Лента кратно резу {0} мм: {1} мм, паз без ленты {2} мм',
                      'LED strip in cut steps of {0} mm: {1} mm, groove without strip {2} mm'),
    'lbl_type':      ('Тип неона:', 'Neon type:'),
    'type_classic':  ('Светодиодный неон (лента внутри)', 'LED neon (strip inside)'),
    'type_neon2':    ('Неон 2.0 (рассеиватель в пазу, лента отдельно)', 'Neon 2.0 (diffuser in a groove, separate strip)'),
    'lbl_cut':       ('Кратность реза, мм:', 'Cut step, mm:'),
    'chk_fit':       ('Подгонять линии под кратность реза (укорачивать свободные концы)', 'Fit lines to the cut step (shorten free ends)'),
    'lbl_trim':      ('Укорачивать:', 'Shorten:'),
    'trim_both':     ('поровну с обоих концов', 'equally at both ends'),
    'trim_end':      ('только с конца линии', 'only at the line end'),
    'chk_ask_run':   ('Показывать это окно при каждом запуске (выключить — в Настройках)', 'Show this window on every run (turn back on in Settings)'),
    'btn_run':       ('Построить', 'Build'),
    'upd_net_hint':  ('\n\nВозможно, GitHub недоступен из вашей сети (у части провайдеров он блокируется). Можно скачать новую версию вручную: github.com/ShiZa039/NeonCenterline/releases',
                      '\n\nGitHub may be unreachable from your network. You can download the new version manually: github.com/ShiZa039/NeonCenterline/releases'),
    'lbl_ref':       ('Курсив — шрифт как образец (без учёта фрезы):', 'Script — font as a reference (cutter ignored):'),
    'ref_off':       ('нет: фрезеровать сам контур', 'no: mill the outline itself'),
    'ref_tip':       ('да, линия до кончика штриха', 'yes, line to the stroke tip'),
    'ref_half':      ('да, отступ на полширины штриха', 'yes, inset by half the stroke width'),
    'lbl_endoff':    ('Отступ конца линии от края, мм:', 'Line end inset from the edge, mm:'),
    'endoff_default':('D/2 (радиус фрезы)', 'D/2 (cutter radius)'),
    'fallback_lang': ('Язык интерфейса: Да — русский, Нет — English, Отмена — авто.',
                      'Interface language: Yes — Russian, No — English, Cancel — auto.'),
    'fallback_upd':  ('Проверять обновления раз в день?', 'Check for updates once a day?'),
    'fallback_ask':  ('Спрашивать диаметр при каждом запуске?', 'Ask for the diameter on every run?'),
    'clean_title':   ('Очистить контур', 'Clean outline'),
    'clean_none':    ('В выделении нет кривых и текста (прямоугольники и эллипсы не очищаются — наложений в них нет).',
                      'The selection has no curves or text (rectangles and ellipses are skipped — they have no overlaps).'),
    'clean_nochange':('Наложений и петель не найдено — объекты не изменены.', 'No overlaps or loops found — nothing was changed.'),
    'clean_report':  ('Очищено объектов: {0} из {1}.\nПересечений контуров убрано: {2}.\nЗамкнутых контуров было {3}, стало {4}.\n\nКаждый объект — одна кривая.',
                      'Cleaned {0} of {1} objects.\nOutline crossings removed: {2}.\nClosed outlines: {3} before, {4} after.\n\nEach object is one curve.'),
    'clean_skipped': ('Пропущено объектов (не кривые и не текст): {0}.', 'Skipped {0} objects that are neither curves nor text.'),
    'simp_title':    ('Упростить контур', 'Simplify outline'),
    'simp_none':     ('В выделении нет кривых. Текст и фигуры сначала переведите в кривые (Ctrl+Q).',
                      'The selection has no curves. Convert text and shapes to curves first (Ctrl+Q).'),
    'simp_report':   ('Допуск {0} мм: упрощено кривых {1} из {2}.\nУзлов было {3}, стало {4} (меньше на {5}%).',
                      'Tolerance {0} mm: {1} of {2} curves simplified.\nNodes: {3} before, {4} after ({5}% fewer).'),
    'simp_skipped':  ('Пропущено объектов, которые не кривые: {0} (переведите в кривые — Ctrl+Q).',
                      'Skipped {0} objects that are not curves (convert to curves: Ctrl+Q).'),
    'lbl_simp':      ('Упрощение контура, допуск, мм:', 'Simplify outline, tolerance, mm:'),
    'prompt_simp':   ('Упрощение контура: допуск, мм\n(насколько кривая может отойти от исходной; 0.1 — незаметно)',
                      'Simplify outline: tolerance, mm\n(how far the curve may deviate from the original; 0.1 is invisible)'),
    'bad_simp':      ('Допуск упрощения — число от 0.01 до 5 мм.', 'The simplify tolerance must be a number from 0.01 to 5 mm.'),
    'lbl_simp_tol':  ('Допуск, мм:', 'Tolerance, mm:'),
    'simp_hint':     ('Насколько кривая может отойти от исходной. 0.1 мм — незаметно на глаз и для фрезы; больше — сильнее сглаживает «рваные» контуры после трассировки.',
                      'How far the curve may deviate from the original. 0.1 mm is invisible to the eye and the cutter; more smooths ragged traced outlines harder.'),
    'btn_simp':      ('Упростить', 'Simplify'),
    'chk_simp_ask':  ('Показывать окно упрощения при каждом запуске', 'Show the simplify window on every run'),
    'tb_outdated':   ('Панель «Неон» в CorelDRAW устарела: в этой версии плагина на ней есть новые кнопки. Обновить панель сейчас?\n\n'
                      'Windows попросит права администратора. Затем полностью перезапустите CorelDRAW — новые кнопки появятся сами.',
                      'The "Neon" toolbar in CorelDRAW is outdated: this plugin version has new buttons on it. Update the toolbar now?\n\n'
                      'Windows will ask for administrator rights. Then fully restart CorelDRAW and the new buttons appear by themselves.'),
    'tb_reset_done': ('Панель «Неон» сброшена к набору кнопок этой версии плагина.\n\n{0}',
                      'The "Neon" toolbar is reset to the button set of this plugin version.\n\n{0}'),
    'tb_reset_none': ('Панель «Неон» не удалось сбросить.\n\n{0}\nЕсли панели нет в списке (Окно > Панели инструментов), установите её: '
                      'макрос NeonCenterline.NeonAddon.InstallToolbar, затем полностью перезапустите CorelDRAW.',
                      'Could not reset the "Neon" toolbar.\n\n{0}\nIf the toolbar is not listed (Window > Toolbars), install it: '
                      'macro NeonCenterline.NeonAddon.InstallToolbar, then fully restart CorelDRAW.'),
    'tb_files_old':  ('Файлы панели «Неон» в папке Addons CorelDRAW — от старой версии плагина (или их нет):\n{0}\nНужен набор кнопок [NeonToolbar {1}].\n\n'
                      'Обновить файлы панели сейчас? Windows попросит права администратора, затем полностью перезапустите CorelDRAW.',
                      'The "Neon" toolbar files in the CorelDRAW Addons folder are from an older plugin version (or missing):\n{0}\nButton set [NeonToolbar {1}] is needed.\n\n'
                      'Update the toolbar files now? Windows will ask for administrator rights; then fully restart CorelDRAW.'),
    'grom_title':    ('Люверсы', 'Grommets'),
    'grom_nosel':    ('Выделите баннер (подложку): прямоугольник или замкнутый контур.',
                      'Select the banner (backing): a rectangle or a closed outline.'),
    'grom_none':     ('В выделении нет замкнутого контура, в который люверсы помещаются с таким отступом от края.',
                      'The selection has no closed outline that fits grommets at this edge distance.'),
    'grom_report':   ('Люверсов: {0} (объектов: {1}).\nОт края до центра люверса {2} мм, расстояние между люверсами не больше {3} мм, точка Ø{4} мм.\n'
                      'Точки — на слое баннера, по группе на объект.',
                      'Grommets: {0} (objects: {1}).\nEdge to grommet centre {2} mm, distance between grommets at most {3} mm, point Ø{4} mm.\n'
                      'Points are on the banner layer, one group per object.'),
    'grom_report_own': ('Люверсов: {0} (объектов: {1}).\nОт края до центра люверса {2} мм, расстояние между люверсами не больше {3} мм, точка Ø{4} мм.\n'
                      'Точки — на слое «Люверсы», по группе на объект.',
                      'Grommets: {0} (objects: {1}).\nEdge to grommet centre {2} mm, distance between grommets at most {3} mm, point Ø{4} mm.\n'
                      'Points are on the "Grommets" layer, one group per object.'),
    'grom_report_reinf': ('Усиление углов: ещё по точке в {0} мм от каждого угла.', 'Corner reinforcement: one more point {0} mm from each corner.'),
    'grom_skipped':  ('Пропущено объектов: {0} (нет замкнутого контура или отступ больше размера).',
                      'Objects skipped: {0} (no closed outline, or the edge distance is larger than the object).'),
    'grom_why_nocurve':('не удалось получить контур', 'could not get the outline'),
    'grom_why_open': ('нет замкнутого контура (подпутей: {0}, замкнутых: {1}; концы не сходятся)', 'no closed outline ({0} subpaths, {1} closed; the ends do not meet)'),
    'grom_why_small':('люверсы не помещаются с таким отступом от края', 'grommets do not fit at this edge distance'),
    'grom_t_curve':  ('кривая', 'curve'),
    'grom_t_rect':   ('прямоугольник', 'rectangle'),
    'grom_t_ellipse':('эллипс', 'ellipse'),
    'grom_t_poly':   ('многоугольник', 'polygon'),
    'grom_t_text':   ('текст', 'text'),
    'grom_t_other':  ('объект (тип {0})', 'object (type {0})'),
    'grom_inner':    ('Внутри баннера (рисунок, текст, рамки) — без люверсов: {0}.', 'Inside the banner (artwork, text, frames) — no grommets: {0}.'),
    'grom_layer':    ('Люверсы', 'Grommets'),
    'grom_dot':      ('Люверс', 'Grommet'),
    'grom_group':    ('Люверсы: {0}', 'Grommets: {0}'),
    'lbl_grom_edge': ('От края до центра люверса, мм:', 'Edge to grommet centre, mm:'),
    'lbl_grom_step': ('Расстояние между люверсами, не больше, мм:', 'Distance between grommets, max, mm:'),
    'lbl_grom_dot':  ('Диаметр точки, мм:', 'Point diameter, mm:'),
    'lbl_grom_color': ('Цвет точки:', 'Point colour:'),
    'grom_c_black':  ('Чёрный (K100)', 'Black (K100)'),
    'grom_c_red':    ('Красный (M100 Y100)', 'Red (M100 Y100)'),
    'grom_c_magenta': ('Пурпурный (M100)', 'Magenta (M100)'),
    'grom_c_blue':   ('Синий (C100 M100)', 'Blue (C100 M100)'),
    'grom_c_green':  ('Зелёный (C100 Y100)', 'Green (C100 Y100)'),
    'grom_c_white':  ('Белый', 'White'),
    'grom_c_other':  ('Другой…', 'Other…'),
    'chk_grom_reinf': ('Усиление углов: ещё точка в, мм', 'Corner reinforcement: extra point at, mm'),
    'chk_grom_hem':  ('Контур под подгиб, выпуск, мм:', 'Hem outline, allowance, mm:'),
    'chk_grom_layer':('Люверсы — на отдельный слой «Люверсы» (иначе — на слой баннера)', 'Grommets on a separate "Grommets" layer (otherwise on the banner layer)'),
    'bad_grom_hem':  ('Выпуск под подгиб — от 0 до 1000 мм.', 'The hem allowance must be between 0 and 1000 mm.'),
    'grom_hem_name': ('Подгиб {0} мм', 'Hem {0} mm'),
    'grom_hem_rep':  ('Контур под подгиб: выпуск {0} мм наружу от края (объектов: {1}) — на слое баннера.', 'Hem outline: {0} mm outside the edge ({1} objects) — on the banner layer.'),
    'grom_hint':     ('В каждом углу — люверс, на сторонах — равномерно, не реже заданного расстояния. Скруглённый угол — тоже угол; '
                      'у круга и овала — равномерно по контуру. Контур под подгиб — линия реза на выпуск наружу от края баннера '
                      '(люверсы — от края, как без подгиба).',
                      'A grommet in every corner, evenly along the sides, never further apart than the given distance. A rounded corner '
                      'counts as a corner; circles and ovals get grommets evenly all round. The hem outline is a cut line the allowance '
                      'outside the banner edge (grommets are still measured from the edge).'),
    'btn_grom':      ('Расставить', 'Place'),
    'bad_grom':      ('Проверьте значения: от края 0–500 мм, расстояние 20–10000 мм, точка 0–100 мм.',
                      'Check the values: edge 0–500 mm, distance 20–10000 mm, point 0–100 mm.'),
    'split_title':   ('Разбить на буквы', 'Split into letters'),
    'split_none':    ('В выделении нет кривых или текста из нескольких букв — разбивать нечего.',
                      'The selection has no curves or text made of several letters — nothing to split.'),
    'split_report':  ('Разбито объектов: {0}, получилось отдельных букв и знаков: {1}. Дырки остались в своих буквах, точки и акценты (Ё, Й, i, !, ?) — со своей буквой; детали внутри дырок (буква в «®», точка в нуле) — отдельными объектами. '
                      'Объектов из одной буквы — не тронуты: {2}.\n\nЕсли буквы налезают друг на друга, сначала «Очистить контур».',
                      'Objects split: {0}, separate letters and signs: {1}. Holes stay in their letters, dots and accents (Ё, Й, i, !, ?) stay with their letter; parts inside holes (the letter in ®, the dot in a zero) are separate objects. '
                      'Single-letter objects left as they were: {2}.\n\nIf letters overlap, run "Clean outline" first.'),
    'noodle_title':  ('Лапша (полосы)', 'Strips'),
    'lbl_noodle_len':('Длина лапши, мм:', 'Strip length, mm:'),
    'lbl_noodle_wid':('Ширина лапши, мм:', 'Strip width, mm:'),
    'lbl_noodle_cnt':('Количество, шт:', 'Number of strips:'),
    'lbl_noodle_overh':('Хвосты горизонтальных резов, мм:', 'Tails of horizontal cuts, mm:'),
    'lbl_noodle_overv':('Хвосты вертикальных отрезов, мм:', 'Tails of vertical end cuts, mm:'),
    'chk_noodle_tool':('Фреза — диаметр, мм:', 'Router — cutter diameter, mm:'),
    'bad_noodle_tool':('Диаметр фрезы — от 0 до 100 мм.', 'The cutter diameter must be between 0 and 100 mm.'),
    'noodle_hint':   ('Полосы для плоттера, лазера, фрезера. Порядок резки — порядок объектов: горизонтальные резы сверху вниз зигзагом '
                      '(направления чередуются, станок не ходит вхолостую), в самом конце списка — два вертикальных отреза, тоже по ходу. '
                      'С галочкой «Фреза» резы — по центру фрезы: горизонтальные идут через ширину + диаметр, отрезы — на радиус за концами полос, '
                      'и полосы после фрезы выходят ровно заданного размера. '
                      'Хвосты — выход реза за линию другого реза, чтобы полоса отделилась целиком: лазеру и плоттеру хватает 1–2 мм, фрезе — 2–5 мм запаса. '
                      'Всё — одной группой в центре страницы.',
                      'Strips for a plotter, laser or router. The cutting order is the object order: horizontal cuts top to bottom in a zigzag '
                      '(directions alternate, no idle runs), and at the very end of the list two vertical end cuts, also along the way. '
                      'With "Router" the cuts are cutter centre lines: horizontal ones are spaced by width + diameter, end cuts sit a radius past the strip ends, '
                      'so after the router the strips come out exactly the size you set. '
                      'Tails run a cut past the other cut\'s line so each strip comes off completely: 1–2 mm for a laser or plotter, 2–5 mm of margin for a router. '
                      'One group in the middle of the page.'),
    'btn_noodle':    ('Нарезать', 'Make strips'),
    'bad_noodle':    ('Проверьте значения: длина 0–100000 мм, ширина 0–10000 мм, количество — целое 1–1000, хвосты 0–1000 мм.',
                      'Check the values: length 0–100000 mm, width 0–10000 mm, count a whole number 1–1000, tails 0–1000 mm.'),
    'noodle_group':  ('Лапша: {0} шт · {1} × {2} мм', 'Strips: {0} pcs · {1} × {2} mm'),
    'noodle_report': ('Лапша: {0} полос {1} × {2} мм.\nРезы: {3} горизонтальных сверху вниз зигзагом, затем 2 вертикальных отреза — в конце списка; '
                      'хвосты: горизонтальных {4} мм, вертикальных {5} мм. Габарит с хвостами: {6} × {7} мм.',
                      'Strips: {0} strips {1} × {2} mm.\nCuts: {3} horizontal ones top to bottom in a zigzag, then 2 vertical end cuts at the end of the list; '
                      'tails: horizontal {4} mm, vertical {5} mm. Size with tails: {6} × {7} mm.'),
    'noodle_rep_tool':('Фреза ⌀{0} мм: резы — по центру фрезы, горизонтальные через {1} мм, отрезы через {2} мм — полосы после фрезы {3} × {4} мм.',
                      'Router ⌀{0} mm: the cuts are cutter centre lines, horizontal ones {1} mm apart, end cuts {2} mm apart — strips after the router are {3} × {4} mm.'),
    'noodle_rep_tail':('Одной группой в центре страницы; порядок объектов — порядок резки.',
                      'One group in the middle of the page; the object order is the cutting order.'),
    'box_title':     ('Кубик', 'Box'),
    'lbl_box_l':     ('Длина (Д), наружная, мм:', 'Length, outside, mm:'),
    'lbl_box_w':     ('Ширина (Ш), наружная, мм:', 'Width, outside, mm:'),
    'lbl_box_h':     ('Высота (В), наружная, мм:', 'Height, outside, mm:'),
    'lbl_box_t':     ('Толщина материала, мм:', 'Material thickness, mm:'),
    'lbl_box_e':     ('Высота ступеньки (остаётся у края), мм:', 'Step height (left at the edge), mm:'),
    'lbl_box_c':     ('Зазор в ступеньке, мм:', 'Clearance in the step, mm:'),
    'lbl_box_o':     ('Выход линий ступеньки за край, мм:', 'Step lines run past the edge, mm:'),
    'box_hint':      ('Развёртка кубика под фрезеровку: крышка и дно — со ступенькой по всему краю, перед и зад — со ступенькой '
                      'по боковым краям, бока — гладкие. Размеры — наружные. '
                      'Ступенька (красное) фрезеруется с внутренней стороны: ширина — толщина + зазор, глубина — толщина − высота ступеньки; '
                      'высота ступеньки — сколько материала остаётся у края. Стенки короче на две высоты ступеньки. '
                      'Детали — в центре страницы, каждая своей группой.',
                      'Box layout for a router: the lid and the bottom have a step all round, the front and the back along the side edges, '
                      'the sides are plain. Sizes are outside sizes. '
                      'The step (red) is milled on the inner face: width = thickness + clearance, depth = thickness − step height; '
                      'the step height is how much material is left at the edge. The walls are shorter by two step heights. '
                      'The parts go to the middle of the page, each as its own group.'),
    'btn_box':       ('Построить', 'Build'),
    'bad_box':       ('Проверьте значения: размеры 10–10000 мм, толщина 0–100 мм, высота ступеньки — больше 0 и меньше толщины, '
                      'зазор 0–10 мм, выход линий 0–100 мм; каждый размер кубика — больше двух ширин ступеньки (толщина + зазор).',
                      'Check the values: sizes 10–10000 mm, thickness 0–100 mm, step height above 0 and below the thickness, '
                      'clearance 0–10 mm, lines past the edge 0–100 mm; every box size must exceed two step widths (thickness + clearance).'),
    'box_p0':        ('крышка', 'lid'),
    'box_p1':        ('перед', 'front'),
    'box_p2':        ('дно', 'bottom'),
    'box_p3':        ('зад', 'back'),
    'box_p4':        ('левый бок', 'left side'),
    'box_p5':        ('правый бок', 'right side'),
    'box_part':      ('Кубик: {0} · {1} × {2} мм', 'Box: {0} · {1} × {2} mm'),
    'box_cut':       ('Рез по контуру', 'Cut outline'),
    'box_step_name': ('Ступенька: ширина {0} мм, глубина {1} мм', 'Step: width {0} mm, depth {1} mm'),
    'box_report':    ('Кубик {0} × {1} × {2} мм (наружные размеры), материал {3} мм — 6 деталей:\n'
                      '• крышка и дно — 2 шт {0} × {1}, ступенька по всему краю;\n'
                      '• перед и зад — 2 шт {0} × {4}, ступенька по боковым краям;\n'
                      '• бока — 2 шт {4} × {5}, гладкие.',
                      'Box {0} × {1} × {2} mm (outside sizes), material {3} mm — 6 parts:\n'
                      '• lid and bottom — 2 pcs {0} × {1}, step all round;\n'
                      '• front and back — 2 pcs {0} × {4}, step along the side edges;\n'
                      '• sides — 2 pcs {4} × {5}, plain.'),
    'box_rep_step':  ('Ступенька (красное, фрезеровать с внутренней стороны): ширина {0} мм (толщина + зазор {1}), глубина {2} мм — у края остаётся {3} мм. '
                      'Линии ступеньки у переда и зада выходят за край на {4} мм.',
                      'Step (red, milled on the inner face): width {0} mm (thickness + clearance {1}), depth {2} mm — {3} mm is left at the edge. '
                      'The step lines of the front and the back run {4} mm past the edge.'),
    'box_rep_tail':  ('Чёрное — рез по контуру. Каждая деталь — своя группа, все детали выделены: разложить на лист — «Раскладка ▾» → «Раскладка на листы».',
                      'Black is the cut outline. Each part is its own group and all parts are selected: to lay them out on a sheet — Layout ▾ → "Nest on sheets".'),
    'nm_title':      ('Сохранить по правилам', 'Save by rules'),
    'nm_dir':        ('Папка:', 'Folder:'),
    'nm_dir_btn':    ('Выбрать папку…', 'Choose folder…'),
    'nm_name':       ('Имя файла:', 'File name:'),
    'nm_rules_btn':  ('Правила…', 'Rules…'),
    'nm_rules_lbl':  ('Правила имени: {0}', 'Naming rules: {0}'),
    'nm_hint':       ('Размеры — как в имени: «3000 х 2500 х 500» станет 3000x2500x500. Номер — следующий по порядку в папке, можно поправить. '
                      'Шаблон имени и списки — в файле правил (кнопка «Правила…»).',
                      'Sizes as in the name: "3000 x 2500 x 500" becomes 3000x2500x500. The number is the next one in the folder; you can change it. '
                      'The name template and the lists are in the rules file (the "Rules…" button).'),
    'btn_nm_save':   ('Сохранить', 'Save'),
    'nm_pick_dir':   ('Папка для сохранения', 'Folder to save to'),
    'nm_pick_rules': ('Файл правил или папка для него (например, общая для отдела)', 'Rules file or a folder for it (for example, a shared one)'),
    'nm_rules_menu': ('Файл правил имени:\n{0}\n\nДа — открыть в Блокноте. Поправьте, сохраните и закройте Блокнот — окно перечитает правила.\n'
                      'Нет — выбрать другой файл правил или папку (например, общую для всего отдела: если файла там нет, он создастся из образца).\n'
                      'Отмена — ничего не менять.',
                      'Naming rules file:\n{0}\n\nYes — open it in Notepad. Edit, save and close Notepad — the window re-reads the rules.\n'
                      'No — choose another rules file or a folder (for example, one shared by the whole team: if there is no file, one is created from the sample).\n'
                      'Cancel — change nothing.'),
    'nm_exists':     ('Файл уже есть:\n{0}\n\nЗаменить?', 'The file already exists:\n{0}\n\nReplace it?'),
    'nm_empty':      ('Имя файла пустое — заполните поля.', 'The file name is empty — fill in the fields.'),
    'nm_nodir':      ('Папка не найдена:\n{0}\n\nВыберите папку кнопкой «Выбрать папку…».', 'Folder not found:\n{0}\n\nChoose a folder with "Choose folder…".'),
    'nm_err_save':   ('Не удалось сохранить файл:\n{0}\n\n{1}', 'Could not save the file:\n{0}\n\n{1}'),
    'nm_ask':        ('Имя файла (без .cdr). Папка:\n{0}', 'File name (without .cdr). Folder:\n{0}'),
    'nm_tpl_default':('{печать}_{материал}_{размеры}_{клиент}_{номер}', '{print}_{material}_{size}_{client}_{number}'),
    'nm_sample':     ('# Правила имени файла для кнопки «Сохранить по правилам» (плагин NeonCenterline).\n'
                      '# Строки с # — комментарии. Файл можно положить в общую папку — тогда правила одни на весь отдел\n'
                      '# (в окне сохранения: «Правила…» -> «Нет» -> выбрать этот файл или папку).\n'
                      '#\n'
                      '# [шаблон] — как собирается имя: части в фигурных скобках, между ними — разделители.\n'
                      '#   {номер} — порядковый номер файла в папке (плагин подставляет следующий);\n'
                      '#   {размеры} — поле размеров: «3000 х 2500 х 500» станет 3000x2500x500;\n'
                      '#   часть, для которой ниже есть раздел-список, — выпадающий список; без списка — простое поле, как {клиент}.\n'
                      '# Списки: «код = расшифровка». В имя файла идёт код, в окне видна расшифровка.\n'
                      '# Своя часть: допишите, например, {ламинация} в шаблон и раздел [ламинация] со списком.\n'
                      '\n'
                      '[шаблон]\n'
                      '{печать}_{материал}_{размеры}_{клиент}_{номер}\n'
                      '\n'
                      '[печать]\n'
                      '720 = Интерьерная печать\n'
                      '\n'
                      '[материал]\n'
                      'block = Баннер блэкаут\n',
                      '# File naming rules for the "Save by rules" button (NeonCenterline plugin).\n'
                      '# Lines starting with # are comments. Put this file in a shared folder to give the whole team the same rules\n'
                      '# (in the save window: "Rules…" -> "No" -> choose this file or its folder).\n'
                      '#\n'
                      '# [template] — how the name is built: parts in curly braces, separators between them.\n'
                      '#   {number} — the file\'s sequence number in the folder (the plugin fills in the next one);\n'
                      '#   {size} — the size field: "3000 x 2500 x 500" becomes 3000x2500x500;\n'
                      '#   a part with a list section below is a drop-down list; without a list it is a plain field, like {client}.\n'
                      '# Lists: "code = description". The code goes into the file name, the window shows the description.\n'
                      '# Your own part: add, for example, {lamination} to the template and a [lamination] section with a list.\n'
                      '\n'
                      '[template]\n'
                      '{print}_{material}_{size}_{client}_{number}\n'
                      '\n'
                      '[print]\n'
                      '720 = Indoor print\n'
                      '\n'
                      '[material]\n'
                      'block = Blackout banner\n'),
    'dxf_title':     ('Импорт DXF пачкой', 'Batch DXF import'),
    'lbl_dxf_dir':   ('Папка с файлами DXF:', 'Folder with DXF files:'),
    'dxf_pick':      ('Папка с файлами DXF', 'Folder with DXF files'),
    'dxf_count':     ('Файлов DXF в папке: {0}', 'DXF files in the folder: {0}'),
    'lbl_dxf_units': ('Единицы:', 'Units:'),
    'dxf_u_metric':  ('Метрические (1 единица = 1 мм)', 'Metric (1 unit = 1 mm)'),
    'dxf_u_english': ('Английские (1 единица = 1 дюйм)', 'English (1 unit = 1 inch)'),
    'dxf_u_auto':    ('Авто (по файлу)', 'Automatic (from the file)'),
    'chk_dxf_reduce':('Сокращать число узлов', 'Auto-reduce nodes'),
    'chk_dxf_group': ('Каждый файл — группой с именем файла', 'Each file as a group named after the file'),
    'lbl_dxf_gap':   ('Расстояние между деталями, мм:', 'Gap between parts, mm:'),
    'dxf_hint':      ('Все DXF из папки импортируются без окна «Импорт файла AutoCAD»: проекция — сверху, масштаб 1:1, '
                      'единицы и узлы — как выбрано здесь. CorelDRAW не сохраняет координаты из файлов, поэтому детали встают рядами '
                      'справа от страницы по порядку имён файлов (2 раньше 10) и остаются выделенными.',
                      'All DXF files in the folder are imported without the "Import AutoCAD file" dialog: top projection, scale 1:1, '
                      'units and nodes as chosen here. CorelDRAW does not keep the coordinates from the files, so the parts are laid out '
                      'in rows to the right of the page in file-name order (2 before 10) and stay selected.'),
    'btn_dxf':       ('Импортировать', 'Import'),
    'bad_dxf_gap':   ('Расстояние между деталями — от 0 до 1000 мм.', 'The gap between parts is 0 to 1000 mm.'),
    'dxf_nofiles':   ('В папке нет файлов DXF:\n{0}', 'No DXF files in the folder:\n{0}'),
    'dxf_prog':      ('Импорт файлов', 'Importing files'),
    'dxf_empty':     ('из файла ничего не импортировалось', 'nothing was imported from the file'),
    'dxf_nogroup':   ('Не удалось сгруппировать объекты файла {0}.', 'Could not group the objects of {0}.'),
    'dxf_red_on':    ('узлы сокращались', 'nodes reduced'),
    'dxf_red_off':   ('узлы не сокращались', 'nodes not reduced'),
    'dxf_report':    ('Импортировано файлов: {0} из {1}, объектов: {2} (за {5} с).\n'
                      'Единицы: {3}; {4}; проекция — сверху, масштаб 1:1.\n'
                      'Детали — рядами справа от страницы, по порядку имён файлов; все выделены: дальше — «Раскладка ▾» → «Раскладка на листы».',
                      'Files imported: {0} of {1}, objects: {2} (in {5} s).\n'
                      'Units: {3}; {4}; top projection, scale 1:1.\n'
                      'The parts are in rows to the right of the page in file-name order and all selected: next — Layout ▾ → "Nest on sheets".'),
    'dxf_rep_fail':  ('Не импортировались ({0}):{1}\n\nПервая ошибка: {2}', 'Not imported ({0}):{1}\n\nFirst error: {2}'),
    'same_title':    ('Одинаковые — в группы', 'Group identical'),
    'same_nosel':    ('Выделите объекты: кривые, текст, фигуры.', 'Select the objects: curves, text, shapes.'),
    'same_none':     ('Одинаковых объектов не найдено: все {0} разные.\n\nОдинаковые — одна форма с точностью до 0,1 мм (без поворота и зеркала) и один цвет.',
                      'No identical objects found: all {0} are different.\n\nIdentical means the same shape within 0.1 mm (no rotation or mirroring) and the same colour.'),
    'same_report':   ('Объектов: {0}, разных форм: {1}.\nОдинаковые собраны в группы: групп {2}, в них объектов {3}. Без пары: {4}.\n\n'
                      'Одинаковые — одна форма с точностью до 0,1 мм (без поворота и зеркала) и один цвет.',
                      'Objects: {0}, different shapes: {1}.\nIdentical ones are grouped: {2} groups with {3} objects. Without a pair: {4}.\n\n'
                      'Identical means the same shape within 0.1 mm (no rotation or mirroring) and the same colour.'),
    'same_list':     ('Формы (штук — габарит — цвет):', 'Shapes (count — size — colour):'),
    'same_line':     ('{0} шт — {1} × {2} мм — {3}', '{0} pcs — {1} × {2} mm — {3}'),
    'same_more':     ('… и ещё форм: {0}', '… and {0} more shapes'),
    'same_group':    ('Одинаковые: {0} шт · {1} × {2} мм', 'Identical: {0} pcs · {1} × {2} mm'),
    'same_failed':   ('Не удалось сгруппировать наборов: {0} (объекты на разных слоях?).', 'Could not group {0} sets (objects on different layers?).'),
    'no_color':      ('без цвета', 'no colour'),
    'nest_title':    ('Раскладка на листы (бета)', 'Nest on sheets (beta)'),
    'nest_beta':     ('⚠ Раскладка в разработке: по контуру — на сетке около 1 мм (на больших листах — крупнее), детали могут встать в дырки букв и внутрь других деталей (галочка «матрёшкой» в окне). Контур детали должен быть замкнутым — иначе внутрь неё может встать деталь даже без «матрёшки». Проверяйте раскладку перед резкой.',
                      '⚠ Nesting is a work in progress: by outline on a grid of about 1 mm (coarser on large sheets); parts may go into letter holes and inside other parts (the "nested" box in the window). A part\'s outline must be closed, otherwise another part may go inside it even without nesting. Check the layout before cutting.'),
    'nest_nosel':    ('Выделите детали для раскладки.', 'Select the parts to nest.'),
    'nest_layer':    ('Раскладка', 'Nesting'),
    'nest_frame':    ('Раскладка: рамка листа {0}', 'Nesting: sheet frame {0}'),
    'nest_labname':  ('Раскладка: подпись листа {0}', 'Nesting: sheet label {0}'),
    'nest_group':    ('Раскладка: лист {0} из {1} · {2}', 'Nesting: sheet {0} of {1} · {2}'),
    'nest_label':    ('Лист {0} из {1} · {2} × {3} мм · {4} · деталей {5} · заполнение {6}%',
                      'Sheet {0} of {1} · {2} × {3} mm · {4} · {5} parts · {6}% filled'),
    'nest_report':   ('Разложено деталей: {0}, листов: {1}.\n{2}Поле от края {3} мм, зазор между деталями {4} мм, {5}.',
                      'Parts nested: {0}, sheets: {1}.\n{2}Edge margin {3} mm, gap between parts {4} mm, {5}.'),
    'nest_how_c0':   ('по контуру, без поворота', 'by outline, no rotation'),
    'nest_how_c1':   ('по контуру, с поворотом на 180°', 'by outline, rotation by 180°'),
    'nest_how_c2':   ('по контуру, с поворотами по 90°', 'by outline, rotation in 90° steps'),
    'nest_how_box':  ('по габаритам, без поворота', 'by bounding boxes, no rotation'),
    'nest_how_noin': (', не внутрь других деталей', ', not inside other parts'),
    'nest_rep_sheet':('Лист {0} × {1} мм (длина × ширина). ', 'Sheet {0} × {1} mm (length × width). '),
    'nest_rep_auto': ('Ширина листа {0} мм, длина по раскладке ({1}–{2} мм, вверх до 10 мм). ',
                      'Sheet width {0} mm, length to fit the parts ({1}–{2} mm, rounded up to 10 mm). '),
    'nest_rep_color':('{0}: листов {1}, деталей {2}, заполнение {3}%', '{0}: {1} sheets, {2} parts, {3}% filled'),
    'nest_rep_widths':(' (длина: {0})', ' (length: {0})'),
    'nest_rep_tail': ('Каждый лист — группа справа от выделения на слое деталей: рамка, подпись и детали (подписи можно отключить в окне). '
                      'Заполнение — по габаритам деталей.',
                      'Each sheet is a group to the right of the selection on the parts\' layer: frame, label and parts (labels can be turned off in the window). '
                      'Fill is by part bounding boxes.'),
    'nest_rep_tail_c': ('Каждый лист — группа справа от выделения на слое деталей: рамка, подпись и детали (подписи можно отключить в окне). '
                      'Заполнение — по площади деталей (дырки не в счёт).',
                      'Each sheet is a group to the right of the selection on the parts\' layer: frame, label and parts (labels can be turned off in the window). '
                      'Fill is by part area (holes excluded).'),
    'nest_unfit':    ('Больше рабочего поля листа, оставлены на месте: {0}.', 'Larger than the sheet working area, left in place: {0}.'),
    'nest_none':     ('Ни одна деталь не помещается на лист с такими полями.', 'No part fits on the sheet with these margins.'),
    'all_colors':    ('все цвета', 'all colours'),
    'lbl_nest_size': ('Готовый размер:', 'Preset size:'),
    'lbl_nest_len':  ('Длина листа, мм:', 'Sheet length, mm:'),
    'lbl_nest_wid':  ('Ширина листа, мм:', 'Sheet width, mm:'),
    'prompt_nest_size': ('Лист: длина × ширина, мм (например 900x600):', 'Sheet: length × width, mm (e.g. 900x600):'),
    'lbl_nest_margin': ('Поле от края листа, мм:', 'Margin from the sheet edge, mm:'),
    'lbl_nest_gap':  ('Зазор между деталями, мм:', 'Gap between parts, mm:'),
    'chk_nest_color':('Каждый цвет — на свои листы', 'Each colour on its own sheets'),
    'lbl_nest_method': ('Раскладка:', 'Nesting:'),
    'nest_m_contour':('по контуру — плотнее', 'by outline — tighter'),
    'nest_m_rot180': ('по контуру, поворот на 180°', 'by outline, rotate by 180°'),
    'nest_m_rot90':  ('по контуру, повороты по 90°', 'by outline, rotate in 90° steps'),
    'nest_m_box':    ('по габаритам — быстрее', 'by bounding boxes — faster'),
    'chk_nest_groups':('Группы — целиком (каждая группа — одна деталь)', 'Groups stay whole (each group is one part)'),
    'chk_nest_keep': ('Оставить оригинал — на листы встают копии деталей', 'Keep the original — copies of the parts go onto the sheets'),
    'nest_rep_kept': ('Оригиналы оставлены на месте, на листах — копии.', 'The originals stay in place; the sheets hold copies.'),
    'chk_nest_inside':('Детали внутрь других (матрёшкой): в дырки букв, рамки', 'Parts inside other parts (nested): letter holes, frames'),
    'lbl_nest_fill': ('Заполнять лист:', 'Fill the sheet:'),
    'nest_fill_cols':('столбцами — сверху вниз', 'in columns — top to bottom'),
    'nest_fill_rows':('рядами — слева направо', 'in rows — left to right'),
    'nest_fill_auto':('как плотнее (авто)', 'as tight as possible (auto)'),
    'chk_nest_labels':('Подписи листов (над рамкой, в группе листа)', 'Sheet labels (above the frame, in the sheet group)'),
    'chk_nest_auto': ('Длина по раскладке, не меньше, мм:', 'Length to fit the parts, at least, mm:'),
    'nest_hint':     ('Бета. Длина — по горизонтали, ширина — по вертикали; размер любой: впишите свой (стол лазера, заготовка), он появится в готовых. '
                      'По контуру — плотнее: детали входят друг в друга, «матрёшкой» — ещё и в дырки букв и рамки; поворот — если материалу всё равно (без текстуры и направления). По габаритам — быстрее. '
                      'Ни одна деталь не ближе поля к краю и зазора к соседней; для фрезы зазор — не меньше её диаметра. '
                      'С галочкой «Длина по раскладке» лист обрезается по деталям. Группы — целиком (таблички, сборки); без галочки разбираются на элементы — так удобно для импорта SVG/DXF одной группой. «Одинаковые» — всегда поштучно.',
                      'Beta. Length is horizontal, width is vertical; any size: type your own (laser bed, offcut) and it appears in the presets. '
                      'By outline is tighter: parts fit into each other, and with "nested" also into letter holes and frames; rotate only if the material allows it (no texture or grain). By bounding boxes is faster. '
                      'No part is closer than the margin to the edge or the gap to another part; for a router, use a gap of at least the cutter diameter. '
                      'With "Length to fit" each sheet is trimmed to the parts. Groups stay whole (plates, assemblies); untick it to split groups into their elements — handy for an SVG/DXF import that comes as one group. "Identical" groups are always nested one by one.'),
    'btn_nest':      ('Разложить', 'Nest'),
    'bad_nest':      ('Проверьте значения: длина и ширина листа 10–100000 мм, поле 0–1000 мм и меньше половины листа, зазор 0–1000 мм, наименьшая длина не больше длины листа.',
                      'Check the values: sheet length and width 10–100000 mm, margin 0–1000 mm and under half the sheet, gap 0–1000 mm, minimum length not above the sheet length.'),
}
