/**
 * Таблица-«база данных» и Telegram-бот: присланный имейл появляется на листе «Задача 2».
 * Токен хранится в свойствах скрипта, а не в коде: копия таблицы его не раскроет.
 */
const LIST_1 = 'Задание №1';
const LIST_2 = 'Задача 2';
const EMAIL = /[\p{L}\p{N}][\p{L}\p{N}._%+\-]*@[\p{L}\p{N}](?:[\p{L}\p{N}\-]*[\p{L}\p{N}])?(?:\.[\p{L}\p{N}](?:[\p{L}\p{N}\-]*[\p{L}\p{N}])?)*\.\p{L}{2,}/gu;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Бот')
    .addItem('1. Создать листы', 'sozdatListy')
    .addItem('2. Подключить бота', 'podklyuchitBota')
    .addItem('Проверить бота', 'proveritBota')
    .addToUi();
}

function sozdatListy() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());

  let a = ss.getSheetByName(LIST_1);
  if (!a) {
    a = ss.insertSheet(LIST_1, 0);
    a.getRange('A1:B8').setValues([
      ['Задание №1', 'Интерактивный отчёт: переходить ли NovaSkill на свой отдел продаж'],
      ['Ссылка на страницу', 'https://acer3353.github.io/portfolio/novaskill/'],
      ['Исходный код', 'https://github.com/acer3353/portfolio/tree/main/novaskill'],
      ['Краткий вывод', 'Рекомендую смешанную модель: 10 своих менеджеров (7 в смене каждый день, график 5/2) и подрядчик на вечера живых вебинаров, 13 человек на 4 часа. Главная проблема в скорости: 64 % контактов приходят с 18:30 до 22:30, а медиана первого ответа 8 ч 40 мин, и желание купить успевает остыть. Поэтому стратегия: как можно больше обработать за первые 4 часа, остальное закончить на следующий день. Порядок: записать в договор с подрядчиком ответ за 15 минут, нанять и обучить своих, рядом проверить ИИ на простых вопросах.'],
      ['Фактическое время работы', 'ВСТАВИТЬ'],
      ['AI-инструменты', 'Claude Code (модель Claude Opus 5.6). Страница на HTML, CSS и JavaScript без библиотек, бот на Google Apps Script.'],
      ['Что предложил ИИ и что изменил я', 'ИИ сначала предложил просто строить свой отдел. Я поставил себя на место клиента: после вебинара он загорелся и рассказывает о курсе семье, а ответ приходит утром. Отсюда моя стратегия: максимум заявок за первые 4 часа. Я предложил смешанную модель, где свои работают каждый день, а подрядчик выходит только на вечера вебинаров, и попросил калькулятор, который показывает, сколько заявок сделано и сколько осталось. Заметил, что 9,2 менеджера по 6,2 часа дают больше часов, чем нужные 48, и что надо узнать, за что платят подрядчику. Добавил сценарий с ИИ. Убрал график заявок по часам, которого нет в задании, и сократил страницу.'],
      ['Следующий шаг', 'Добавить сравнение стоимости подрядчика, своей команды и ИИ, когда появятся цифры.']
    ]);
    a.setColumnWidth(1, 210).setColumnWidth(2, 720);
    a.getRange('A1:B8').setWrap(true).setVerticalAlignment('top');
    a.getRange('A1:A8').setFontWeight('bold');
    a.getRange('A1:B1').setFontSize(13).setFontWeight('bold').setBackground('#e9e1f5');
  }

  let b = ss.getSheetByName(LIST_2);
  if (!b) {
    b = ss.insertSheet(LIST_2, 1);
    b.getRange('A:B').setNumberFormat('@');
    b.getRange('A1:B1').setValues([['Имейл', 'Получен (МСК)']]).setFontWeight('bold').setBackground('#e9e1f5');
    b.setColumnWidth(1, 320).setColumnWidth(2, 180);
    b.setFrozenRows(1);
  }
}

function podklyuchitBota() {
  sozdatListy();
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();

  const t = ui.prompt('Токен бота', 'Вставьте токен из @BotFather:', ui.ButtonSet.OK_CANCEL);
  if (t.getSelectedButton() !== ui.Button.OK) return;
  const u = ui.prompt('Адрес веб-приложения', 'Вставьте адрес, который заканчивается на /exec:', ui.ButtonSet.OK_CANCEL);
  if (u.getSelectedButton() !== ui.Button.OK) return;
  const url = u.getResponseText().trim();
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url)) {
    ui.alert('Адрес должен начинаться с https://script.google.com и заканчиваться на /exec.');
    return;
  }

  const key = Utilities.getUuid();
  props.setProperties({ BOT_TOKEN: t.getResponseText().trim(), KEY: key });
  const r = telegram('setWebhook', {
    url: url + '?key=' + key,
    allowed_updates: ['message'],
    drop_pending_updates: true
  });
  ui.alert(r.ok ? 'Готово. Отправьте боту любой имейл.' : 'Telegram не принял настройки: ' + r.description);
}

function proveritBota() {
  const me = telegram('getMe', {});
  const w = telegram('getWebhookInfo', {});
  const i = w.result || {};
  SpreadsheetApp.getUi().alert(me.ok
    ? 'Бот: @' + me.result.username + '\nПодключён: ' + (i.url ? 'да' : 'нет') + '\nПоследняя ошибка: ' + (i.last_error_message || 'нет')
    : 'Telegram не принял токен: ' + me.description);
}

/** Сюда Telegram присылает сообщения. */
function doPost(e) {
  const key = PropertiesService.getScriptProperties().getProperty('KEY');
  if (key && e && e.parameter && e.parameter.key === key) {
    const update = JSON.parse(e.postData.contents);
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      // Telegram может повторить сообщение, второй раз его не обрабатываем
      const cache = CacheService.getScriptCache();
      const id = 'u' + update.update_id;
      if (!cache.get(id)) {
        cache.put(id, '1', 21600);
        if (update.message) otvetit(update.message);
      }
    } finally {
      lock.releaseLock();
    }
  }
  // Именно HtmlService: ответ ContentService отдаёт 302, и Telegram шлёт сообщение заново
  return HtmlService.createHtmlOutput('ok');
}

function otvetit(message) {
  const chat = message.chat.id;
  const emails = naytiImeyly(message.text || message.caption || '');
  if (!emails.length) {
    telegram('sendMessage', { chat_id: chat, text: 'Пришлите имейл, например name@example.com, и я запишу его в таблицу.' });
    return;
  }
  let text;
  try {
    const res = zapisat(emails);
    text = [
      res.added.length ? 'Записал в таблицу: ' + res.added.join(', ') : '',
      res.known.length ? 'Уже есть в таблице: ' + res.known.join(', ') : ''
    ].filter(String).join('\n');
  } catch (err) {
    console.error(err);
    text = 'Не получилось записать имейл. Попробуйте ещё раз через минуту.';
  }
  telegram('sendMessage', { chat_id: chat, text: text });
}

function naytiImeyly(text) {
  return [...new Set((text.match(EMAIL) || []).map(x => x.toLowerCase()))];
}

function zapisat(emails) {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  const sheet = SpreadsheetApp.openById(id).getSheetByName(LIST_2);
  const last = sheet.getLastRow();
  const have = new Set(last > 1 ? sheet.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]).toLowerCase()) : []);
  const added = emails.filter(x => !have.has(x));
  if (added.length) {
    const now = Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM.yyyy HH:mm');
    sheet.getRange(last + 1, 1, added.length, 2).setNumberFormat('@').setValues(added.map(x => [x, now]));
    SpreadsheetApp.flush();
  }
  return { added: added, known: emails.filter(x => have.has(x)) };
}

function telegram(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  return JSON.parse(r.getContentText());
}
