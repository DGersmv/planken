# Создание Ribbon через Visual Designer - Пошаговая инструкция

## Проблема
Метод `GetCustomUI` не вызывается, потому что VSTO не регистрирует `IRibbonExtensibility` автоматически.

## Решение: Использовать Ribbon Designer

Ribbon Designer - это визуальный редактор в Visual Studio, который автоматически создает все нужные файлы и регистрирует Ribbon правильно.

---

## Шаг 1: Добавить Ribbon через дизайнер

1. **В Visual Studio** убедитесь, что проект `Planken` открыт
2. В **Обозревателе решений** (Solution Explorer) **правой кнопкой мыши** кликните на проекте **Planken**
3. Выберите: **Добавить → Новый элемент...** (Add → New Item...)
4. В открывшемся окне найдите категорию **Office** (или **Visual C# Items → Office**)
5. Выберите **Ribbon (Visual Designer)**
6. В поле **Имя** введите: `Ribbon1`
7. Нажмите **Добавить**

---

## Шаг 2: Настроить Ribbon в дизайнере

После добавления откроется визуальный редактор Ribbon:

1. Вы увидите **вкладку "Ribbon1"** в дизайнере
2. **Переименуйте вкладку:**
   - Кликните на вкладку в дизайнере
   - В окне **Свойства** (Properties) найдите свойство **Label**
   - Измените значение на: `227 Tools`

3. **Добавьте группу:**
   - В **Панели элементов** (Toolbox) найдите **Group**
   - Перетащите **Group** на вкладку "227 Tools"
   - В свойствах группы измените **Label** на: `Отчёты`

4. **Добавьте кнопку:**
   - В **Панели элементов** найдите **Button**
   - Перетащите **Button** в группу "Отчёты"
   - В свойствах кнопки:
     - **Label**: `Отчёт по пиломатериалу`
     - **Size**: `Large`
     - **OfficeImageId**: `HappyFace` (или выберите другую иконку)

---

## Шаг 3: Добавить код обработчика кнопки

1. **Дважды кликните** на кнопку в дизайнере
2. Visual Studio автоматически создаст метод-обработчик
3. В открывшемся файле `Ribbon1.cs` найдите метод `button1_Click` (или похожий)
4. Замените содержимое метода на:

```csharp
private void button1_Click(object sender, RibbonControlEventArgs e)
{
    try
    {
        Globals.ThisAddIn.GenerateLumberReport();
        MessageBox.Show("Отчёт сформирован на Лист2.", "Готово",
            MessageBoxButtons.OK, MessageBoxIcon.Information);
    }
    catch (Exception ex)
    {
        MessageBox.Show("Ошибка при формировании отчёта:\r\n" + ex.Message,
            "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }
}
```

---

## Шаг 4: Удалить старую реализацию IRibbonExtensibility

После создания Ribbon через дизайнер, нужно удалить старую реализацию из `ThisAddIn.cs`:

1. Откройте файл `ThisAddIn.cs`
2. Удалите или закомментируйте:
   - Интерфейс `Office.IRibbonExtensibility` из объявления класса
   - Весь блок `// ----- RIBBON -----` (строки с GetCustomUI, Ribbon_Load, OnLumberReportClick)

Или просто уберите `: Office.IRibbonExtensibility` из строки 15:

**Было:**
```csharp
public partial class ThisAddIn : Office.IRibbonExtensibility
```

**Стало:**
```csharp
public partial class ThisAddIn
```

---

## Шаг 5: Пересобрать проект

1. Нажмите **Ctrl+Shift+B** (или **Сборка → Пересобрать решение**)
2. Убедитесь, что нет ошибок компиляции

---

## Шаг 6: Протестировать

1. Нажмите **F5** для запуска в режиме отладки
2. Excel должен открыться
3. Проверьте наличие вкладки **"227 Tools"** в ленте Excel
4. Нажмите кнопку **"Отчёт по пиломатериалу"**

---

## Альтернатива: Если Ribbon Designer недоступен

Если в списке элементов нет "Ribbon (Visual Designer)", возможно нужно:

1. Установить **Visual Studio Tools for Office (VSTO)**
2. Или использовать другой подход (см. ниже)

---

## Что происходит автоматически

Когда вы используете Ribbon Designer, Visual Studio автоматически:

✅ Создает файлы `Ribbon1.cs` и `Ribbon1.Designer.cs`
✅ Регистрирует Ribbon в манифесте надстройки
✅ Настраивает правильную реализацию IRibbonExtensibility
✅ Создает все необходимые связи

Это намного надежнее, чем ручная реализация IRibbonExtensibility!

---

## Если возникли проблемы

1. **Ошибка компиляции:** Проверьте, что метод `GenerateLumberReport` публичный в `ThisAddIn.cs`
2. **Ribbon не появляется:** Убедитесь, что проект пересобран и надстройка переустановлена
3. **Кнопка не работает:** Проверьте, что обработчик события правильно подключен


