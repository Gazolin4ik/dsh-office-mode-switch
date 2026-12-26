# @local/office-mode-switch

Плагин для DSH Desktop: переключение режима вывода **Word / Excel** в композере
**любой** сессии, а не только на стартовом экране пустого чата.

## Зачем

Штатные кнопки Word/Excel у хоста зарегистрированы в слоте
`conversation.hero.modeActions` — он существует только у пустой сессии, а панель
шаблонов (`conversation.hero.dock` / `conversation.composer.dock`) дополнительно
проверяет `session.blank === true`. Поэтому после первого сообщения режим из UI
поменять нечем, хотя сервер (`selectDocumentMode` + RPC `office-templates`
`{endpoint:'mode'}`) это умеет в любой момент.

Плагин добавляет в `conversation.input.dock` — строку **над карточкой композера**,
вне её, — две кнопки `Word` / `Excel`:

- вид и положение повторяют штатную строку пустой сессии (`PPT Word Excel` справа
  над карточкой): тихие чипы 28 px, иконка 18 px + подпись 13 px/500, отступ
  справа 20 px, ширина строки = `--dsh-composer-card-max-width` + 2 ×
  `--dsh-composer-side-clearance`;
- строка не входит в поле ввода, поэтому текст никогда не сужается (раньше пилюли
  стояли в `conversation.input.accessory` — внутри `promptRow`, рядом с
  placeholder, и отнимали у поля ширину);
- показывает текущий режим сессии (запрашивает `state` при монтировании);
- клик по неактивной кнопке ставит режим (`mode: 'word' | 'excel'`), активная
  подсвечена тоном `--dsw-alias-state-business-primary` (как выбранный PPT-чип);
- клик по активной возвращает обычный диалог (`mode: null`);
- на пустой сессии компонент не рисуется — там работают штатные кнопки;
- ошибки RPC показываются в строке, но не ломают ввод.

Смена режима заставляет хост на следующем запросе заменить вставленный
snapshot-контекст (`«当前输出格式…»` + скилл `office-docx` / `office-xlsx`)
на новый.

## Состав

| файл | назначение |
|---|---|
| `package.json` | манифест: `dsh.bundle.patch`, `dsh.client` (`platform: web`, `inject` содержит `dsh-desktop-workbenches`) |
| `index.js` | host-половина, пустая: всё в клиенте |
| `client.js` | клиентский бандл в формате `window.__ModuleLoader__.load({ id, factory })`; строка `.oms-dock` регистрируется в `conversation.input.dock`, стили вставляет сам в `<style data-office-mode-switch>` |
| `cordis.patch.yml` | вставка строки плагина в дерево |
| `locale/{ru,en}.json` | название/описание строки в списке плагинов |
| `icon.svg` | иконка строки |
| `test-bundle.mjs` | проверка без браузера: регистрация слота, гейт по `blank`, кнопки |

## Сборка и установка

```powershell
# собрать package/ + tgz (npm-конвенция: package/ внутри архива)
$src = "C:\Users\zinin\dsh-plugins\office-mode-switch"
$stage = "C:\Users\zinin\dsh-plugins\build"
Remove-Item $stage -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force "$stage\package\locale" | Out-Null
Copy-Item "$src\package.json","$src\index.js","$src\client.js","$src\cordis.patch.yml","$src\icon.svg" "$stage\package\" -Force
Copy-Item "$src\locale\*" "$stage\package\locale\" -Force
tar.exe -czf "C:\Users\zinin\dsh-plugins\office-mode-switch-1.1.1.tgz" -C $stage package
```

Дальше — `install_local_workbench` с этим `.tgz` (`replace: false` для первой
установки). Проверка бандла до установки:

```powershell
node C:\Users\zinin\dsh-plugins\office-mode-switch\test-bundle.mjs C:\Users\zinin\dsh-plugins\office-mode-switch\client.js
```

## Обновление и откат

- Правка `client.js` требует переустановки с `replace: true`: «replacing an
  installed package requires restart to load a fresh JavaScript module
  generation» (проверка ломается без перезапуска приложения).
- Отключить без удаления: панель Plugins → строка «Переключение Word/Excel в
  сессии» → выключить. Удалить: кнопка удаления там же.
- Ручной откат, если панель недоступна: убрать `@local/office-mode-switch` из
  `profiles/web/package.json` (`dependencies` и `dsh.profile.bundles`) и из
  `profiles/.generations/desired.json`, затем перезапустить Desktop.

## Ограничения

- Панель шаблонов (каталог офисных кейсов) у хоста по-прежнему привязана к
  пустой сессии: плагин её не рисует.
- PPT переключается плагином `dsh-ppt` (свой слот и своё состояние
  `presentationMode`), в этот бандл не входит.
