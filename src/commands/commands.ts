/* global Office, Word */

Office.onReady(() => {
  // связываем имя функции из манифеста с реализацией
  Office.actions.associate("onImproveSelection", onImproveSelection);
});

/**
 * Вызывается при выборе пункта контекстного меню "Улучшить с ИИ".
 */
async function onImproveSelection(event: Office.AddinCommands.Event) {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();
      
      const text = selection.text.trim();
      if (!text) {
        // Показываем уведомление если текст не выделен
        Office.context.ui.displayDialogAsync(
          "data:text/html,<html><body><p>Пожалуйста, выделите текст для улучшения.</p></body></html>",
          { height: 20, width: 30 },
          (result) => {
            if (result.status === Office.AsyncResultStatus.Succeeded) {
              setTimeout(() => {
                result.value.close();
              }, 2000);
            }
          }
        );
        event.completed();
        return;
      }

      // сохраняем выделенный текст для панели
      await saveSelectionToRoamingSettings(text);
      
      // сигнализируем панели, что нужно улучшить текст
      await saveActionToRoamingSettings("improve");

      // открываем панель задач (если закрыта)
      if (Office.addin && Office.addin.showAsTaskpane) {
        await Office.addin.showAsTaskpane();
      }

      console.log("Текст сохранен для улучшения:", makePreview(text));
    });
  } catch (e) {
    console.error("Ошибка в onImproveSelection:", e);
  } finally {
    event.completed(); // обязательно завершить обработчик
  }
}

/**
 * Сохраняем выделенный текст и его "превью" в roamingSettings,
 * чтобы taskpane.ts смог их прочитать.
 */
function saveSelectionToRoamingSettings(text: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const settings = Office.context.roamingSettings;
    settings.set("lastSelectionFull", text);
    settings.set("lastSelectionPreview", makePreview(text));
    settings.set("lastSelectionTimestamp", Date.now().toString());
    
    settings.saveAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
      } else {
        reject(result.error);
      }
    });
  });
}

/**
 * Сохраняем действие для панели (улучшение, перевод и т.д.)
 */
function saveActionToRoamingSettings(action: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const settings = Office.context.roamingSettings;
    settings.set("pendingAction", action);
    settings.set("actionTimestamp", Date.now().toString());
    
    settings.saveAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
      } else {
        reject(result.error);
      }
    });
  });
}

/** 
 * Берём первые 10 слов и добавляем "…" 
 */
function makePreview(text: string): string {
  const words = text.trim().split(/\s+/);
  const maxWords = 10;
  if (words.length <= maxWords) return text;
  return words.slice(0, maxWords).join(" ") + " …";
}

/**
 * Дополнительная функция для обработки других команд (если понадобится)
 */
async function onTranslateSelection(event: Office.AddinCommands.Event) {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();
      
      const text = selection.text.trim();
      if (!text) {
        event.completed();
        return;
      }

      await saveSelectionToRoamingSettings(text);
      await saveActionToRoamingSettings("translate");

      if (Office.addin && Office.addin.showAsTaskpane) {
        await Office.addin.showAsTaskpane();
      }
    });
  } catch (e) {
    console.error("Ошибка в onTranslateSelection:", e);
  } finally {
    event.completed();
  }
}

/**
 * Функция для обработки любого выделенного текста
 */
async function onProcessSelection(event: Office.AddinCommands.Event) {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();
      
      const text = selection.text.trim();
      if (!text) {
        event.completed();
        return;
      }

      // Просто сохраняем текст и открываем панель без конкретного действия
      await saveSelectionToRoamingSettings(text);

      if (Office.addin && Office.addin.showAsTaskpane) {
        await Office.addin.showAsTaskpane();
      }
    });
  } catch (e) {
    console.error("Ошибка в onProcessSelection:", e);
  } finally {
    event.completed();
  }
}

// Регистрируем дополнительные команды (если нужны)
Office.onReady(() => {
  Office.actions.associate("onTranslateSelection", onTranslateSelection);
  Office.actions.associate("onProcessSelection", onProcessSelection);
});