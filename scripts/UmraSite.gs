const UMRA_PAGES_CONFIG = Object.freeze({
  sheet: 'Для сайта',
  menu: 'Сайт Umra-Vlg',
  endpoint: 'https://api.github.com/repos/Auskraft/Umra-Vlg/contents/data/collection.json',
  branch: 'main',
  tokenProperty: 'UMRA_PAGES_GITHUB_TOKEN',
  scheduleStateProperty: 'UMRA_PAGES_SCHEDULE_ENABLED',
  scheduleHandler: 'umraPagesUpdateOnSchedule',
  checkbox: 'E5',
  checkboxLabel: 'Обновить сайт Umra-Vlg',
});

class UmraPagesError extends Error {}

function onOpen() {
  umraPagesAddMenu();
}

function umraPagesAddMenu() {
  const menu = SpreadsheetApp.getUi().createMenu(UMRA_PAGES_CONFIG.menu)
    .addItem('Обновить сейчас', 'umraPagesUpdateNow')
    .addSeparator()
    .addItem('Сохранить токен GitHub', 'umraPagesSaveToken');
  const scheduleState = PropertiesService.getUserProperties().getProperty(UMRA_PAGES_CONFIG.scheduleStateProperty);
  if (scheduleState === 'true') {
    menu.addItem('Отключить обновление каждые 15 минут', 'umraPagesDisableSchedule');
  } else if (scheduleState === 'false') {
    menu.addItem('Включить обновление каждые 15 минут', 'umraPagesEnableSchedule');
  } else {
    menu.addItem('Проверить автообновление', 'umraPagesRefreshScheduleState');
  }
  menu.addItem('Добавить флажок обновления', 'umraPagesEnableCheckbox').addToUi();
}

function umraPagesSaveToken() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.prompt(
    'Токен GitHub',
    'Вставьте fine-grained токен для Umra-Vlg с разрешением Contents: Read and write. После сохранения скрипт добавит флажок и запустит обновление каждые 15 минут.',
    ui.ButtonSet.OK_CANCEL,
  );
  if (answer.getSelectedButton() !== ui.Button.OK) return;

  const token = answer.getResponseText().trim();
  if (!/^github_pat_[a-zA-Z0-9_]+$/.test(token)) {
    SpreadsheetApp.getActiveSpreadsheet().toast('Введите fine-grained токен GitHub.', UMRA_PAGES_CONFIG.menu);
    return;
  }
  PropertiesService.getUserProperties().setProperty(UMRA_PAGES_CONFIG.tokenProperty, token);
  umraPagesEnableSchedule();
  umraPagesEnableCheckbox();
  umraPagesUpdateNow();
}

function umraPagesUpdateNow() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const updated = umraPagesPublishData();
    book.toast(updated ? 'Данные переданы в GitHub. Публикация сайта запускается автоматически.'
      : 'Актуальные данные уже в GitHub.', UMRA_PAGES_CONFIG.menu);
  } catch (error) {
    book.toast(umraPagesErrorMessage(error), UMRA_PAGES_CONFIG.menu, 10);
  }
}

function umraPagesEnableSchedule() {
  umraPagesConfigureSchedule(true);
}

function umraPagesDisableSchedule() {
  umraPagesConfigureSchedule(false);
}

function umraPagesRefreshScheduleState() {
  umraPagesConfigureSchedule();
}

function umraPagesConfigureSchedule(enabled) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const lock = LockService.getUserLock();
    if (!lock.tryLock(5000)) throw new UmraPagesError('Расписание уже обновляется. Повторите чуть позже.');

    let isEnabled;
    try {
      const triggers = umraPagesScheduleTriggers();
      if (enabled === true) {
        umraPagesReadToken();
        if (!triggers.length) {
          ScriptApp.newTrigger(UMRA_PAGES_CONFIG.scheduleHandler).timeBased().everyMinutes(15).create();
        }
      } else if (enabled === false) {
        for (const trigger of triggers) ScriptApp.deleteTrigger(trigger);
      }
      isEnabled = umraPagesScheduleTriggers().length > 0;
      PropertiesService.getUserProperties().setProperty(UMRA_PAGES_CONFIG.scheduleStateProperty, String(isEnabled));
    } finally {
      lock.releaseLock();
    }

    umraPagesAddMenu();
    const status = isEnabled ? 'включено' : 'отключено';
    book.toast(`Обновление каждые 15 минут ${status} для вашей учётной записи.`, UMRA_PAGES_CONFIG.menu);
  } catch (error) {
    book.toast(umraPagesErrorMessage(error), UMRA_PAGES_CONFIG.menu, 10);
  }
}

function umraPagesScheduleTriggers() {
  return ScriptApp.getProjectTriggers().filter((trigger) =>
    trigger.getHandlerFunction() === UMRA_PAGES_CONFIG.scheduleHandler && trigger.getEventType() === ScriptApp.EventType.CLOCK);
}

function umraPagesUpdateOnSchedule() {
  try {
    umraPagesPublishData();
  } catch (error) {
    throw new Error(umraPagesErrorMessage(error));
  }
}

function umraPagesEnableCheckbox() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  try {
    umraPagesReadToken();
    const sheet = umraPagesGetSheet(book);
    const label = sheet.getRange('D5');
    const checkbox = sheet.getRange(UMRA_PAGES_CONFIG.checkbox);
    const isExisting = label.getValue() === UMRA_PAGES_CONFIG.checkboxLabel && checkbox.isChecked() !== null;
    if (!isExisting && (!label.isBlank() || !checkbox.isBlank() || label.isPartOfMerge() || checkbox.isPartOfMerge())) {
      throw new UmraPagesError('Флажок не добавлен. Ячейки D5 и E5 должны быть свободны.');
    }
    if (!isExisting) {
      label.setValue(UMRA_PAGES_CONFIG.checkboxLabel);
      checkbox.insertCheckboxes();
    }
    if (!umraPagesHasTrigger('umraPagesUpdateOnCheckbox')) {
      ScriptApp.newTrigger('umraPagesUpdateOnCheckbox').forSpreadsheet(book).onEdit().create();
    }
    book.toast('Флажок обновления доступен на листе «Для сайта».', UMRA_PAGES_CONFIG.menu);
  } catch (error) {
    book.toast(umraPagesErrorMessage(error), UMRA_PAGES_CONFIG.menu, 10);
  }
}

function umraPagesUpdateOnCheckbox(event) {
  const range = event?.range;
  if (!range || range.getSheet().getName() !== UMRA_PAGES_CONFIG.sheet
      || range.getA1Notation() !== UMRA_PAGES_CONFIG.checkbox || range.isChecked() !== true) return;

  try {
    umraPagesPublishData();
  } catch (error) {
    throw new Error(umraPagesErrorMessage(error));
  } finally {
    range.uncheck();
  }
}

function umraPagesHasTrigger(handlerName) {
  return ScriptApp.getProjectTriggers().some((trigger) => trigger.getHandlerFunction() === handlerName);
}

function umraPagesReadToken() {
  const token = PropertiesService.getUserProperties().getProperty(UMRA_PAGES_CONFIG.tokenProperty);
  if (!token) throw new UmraPagesError('Сначала сохраните токен через меню «Сайт Umra-Vlg».');
  return token;
}

function umraPagesGetSheet(book) {
  const sheet = book?.getSheetByName(UMRA_PAGES_CONFIG.sheet);
  if (!sheet) throw new UmraPagesError('Лист «Для сайта» не найден.');
  return sheet;
}

function umraPagesReadData(sheet) {
  const addresses = ['C1', 'B2', 'C2', 'D1', 'D2', 'E1', 'E2', 'F1', 'F2', 'G1', 'G2', 'B4', 'B5', 'B6', 'B7'];
  const ranges = sheet.getRangeList(addresses).getRanges();
  const numericAddresses = new Set(['D2', 'E2', 'F2', 'G2']);
  const cells = Object.fromEntries(addresses.map((address, index) => {
    const range = ranges[index];
    return [address, numericAddresses.has(address) ? range.getValue() : range.getDisplayValue()];
  }));

  const text = (address) => {
    const value = cells[address];
    if (typeof value !== 'string' || !value.trim() || value.trim().startsWith('#')) {
      throw new UmraPagesError(`Введите текст в ячейку ${address} листа «Для сайта».`);
    }
    return value.trim();
  };
  const number = (address, whole = false) => {
    const value = cells[address];
    if (!Number.isFinite(value) || value < 0 || (whole && !Number.isSafeInteger(value))) {
      throw new UmraPagesError(`Проверьте число в ячейке ${address} листа «Для сайта».`);
    }
    return value;
  };
  const color = (address, fallback) => {
    const value = String(cells[address]).trim();
    if (!value) return fallback;
    if (/^#[0-9a-f]{6}$/i.test(value)) return value.toUpperCase();
    if (/^#[0-9a-f]{3}$/i.test(value)) {
      return '#' + [...value.slice(1)].map((digit) => digit.repeat(2)).join('').toUpperCase();
    }
    throw new UmraPagesError(`Введите цвет в формате HEX в ячейку ${address} листа «Для сайта».`);
  };

  const year = String(cells.C2).trim();
  if (!/^[1-9]\d{3}$/.test(year)) throw new UmraPagesError('Введите четырёхзначный год в ячейку C2.');

  return {
    month: text('C1'),
    title: text('B2'),
    year: Number(year),
    participantsLabel: text('D1'),
    participants: number('D2', true),
    collectedLabel: text('E1'),
    collected: number('E2'),
    goalLabel: text('F1'),
    goal: number('F2'),
    remainingLabel: text('G1'),
    remaining: number('G2'),
    collectedColor: color('B4', '#00F8ED'),
    progressBadgeColor: color('B5', '#DDB36E'),
    progressColor: color('B6', '#00F8ED'),
    textColor: color('B7', '#F7EDDB'),
  };
}

function umraPagesPublishData() {
  const token = umraPagesReadToken();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new UmraPagesError('Обновление уже выполняется. Повторите чуть позже.');

  try {
    const data = umraPagesReadData(umraPagesGetSheet(SpreadsheetApp.getActiveSpreadsheet()));
    const response = umraPagesFetchGitHub(token, `?ref=${UMRA_PAGES_CONFIG.branch}`);
    const status = response.getResponseCode();
    const payload = {
      message: 'Update collection totals',
      content: Utilities.base64Encode(JSON.stringify(data, null, 2) + '\n', Utilities.Charset.UTF_8),
      branch: UMRA_PAGES_CONFIG.branch,
    };

    if (status === 200) {
      let file;
      try {
        file = JSON.parse(response.getContentText());
      } catch (_) {
        throw new UmraPagesError('GitHub вернул неожиданный ответ при чтении данных сайта.');
      }
      if (file?.type !== 'file' || !file.sha || file.encoding !== 'base64' || typeof file.content !== 'string') {
        throw new UmraPagesError('GitHub вернул неожиданный ответ при чтении данных сайта.');
      }
      if (umraPagesContentMatches(file.content, data)) return false;
      payload.sha = file.sha;
    } else if (status !== 404) {
      throw new UmraPagesError(`GitHub вернул HTTP ${status} при чтении данных сайта.`);
    }

    const writeStatus = umraPagesFetchGitHub(token, '', payload).getResponseCode();
    if (writeStatus !== 200 && writeStatus !== 201) {
      throw new UmraPagesError(`GitHub вернул HTTP ${writeStatus} при записи. Проверьте токен и доступ к ветке main.`);
    }
    return true;
  } finally {
    lock.releaseLock();
  }
}

function umraPagesContentMatches(encodedContent, data) {
  try {
    const bytes = Utilities.base64Decode(encodedContent.replace(/\s/g, ''));
    const previous = JSON.parse(Utilities.newBlob(bytes).getDataAsString('UTF-8'));
    const keys = Object.keys(data);
    return previous && Object.keys(previous).length === keys.length
      && keys.every((key) => previous[key] === data[key]);
  } catch (_) {
    return false;
  }
}

function umraPagesFetchGitHub(token, suffix, payload) {
  const options = {
    method: payload ? 'put' : 'get',
    headers: {
      Accept: 'application/vnd.github+json',
      Authorization: `Bearer ${token}`,
      'X-GitHub-Api-Version': '2022-11-28',
    },
    followRedirects: false,
    muteHttpExceptions: true,
  };
  if (payload) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(payload);
  }
  try {
    return UrlFetchApp.fetch(UMRA_PAGES_CONFIG.endpoint + suffix, options);
  } catch (_) {
    throw new UmraPagesError('Не удалось подключиться к GitHub. Повторите позже.');
  }
}

function umraPagesErrorMessage(error) {
  return error instanceof UmraPagesError ? error.message : 'Не удалось обновить данные сайта.';
}
