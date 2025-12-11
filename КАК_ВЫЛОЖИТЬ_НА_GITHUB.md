# Как выложить проект на GitHub

## Шаг 1: Инициализация Git репозитория

1. Откройте PowerShell или Git Bash в папке проекта `D:\Planken`
2. Выполните команды:

```powershell
# Инициализация репозитория
git init

# Добавление всех файлов
git add .

# Первый коммит
git commit -m "Initial commit: Planken Excel Add-in"
```

## Шаг 2: Подключение к удалённому репозиторию

```powershell
# Добавление удалённого репозитория
git remote add origin https://github.com/DGersmv/planken.git

# Проверка подключения
git remote -v
```

## Шаг 3: Загрузка на GitHub

```powershell
# Переименование основной ветки в main (если нужно)
git branch -M main

# Загрузка на GitHub
git push -u origin main
```

Если появится запрос авторизации:
- Используйте Personal Access Token (не пароль)
- Или используйте GitHub Desktop для удобной работы

## Шаг 4: Проверка

Откройте https://github.com/DGersmv/planken и убедитесь, что файлы загружены.

---

## Альтернативный способ через GitHub Desktop

1. Скачайте и установите [GitHub Desktop](https://desktop.github.com/)
2. Откройте GitHub Desktop
3. **File → Add Local Repository**
4. Выберите папку `D:\Planken`
5. Нажмите **Publish repository**
6. Выберите репозиторий `DGersmv/planken`
7. Нажмите **Publish**

---

## Что будет загружено

Благодаря `.gitignore` будут загружены только нужные файлы:
- ✅ Исходный код (`.cs`, `.csproj`, `.sln`)
- ✅ Скрипты установки (`install.ps1`, `uninstall.ps1`)
- ✅ Документация (`.md` файлы)
- ✅ Изображения (`photo/plnk.png`)
- ✅ Файлы ресурсов (`.resx`, `.settings`)

**НЕ будут загружены:**
- ❌ Собранные файлы (`bin/`, `obj/`)
- ❌ Временные файлы
- ❌ Ключи подписи (`.pfx`)

---

## После загрузки

Рекомендуется добавить:
1. **Описание репозитория** на странице GitHub
2. **Темы** (tags): `excel`, `vsto`, `add-in`, `csharp`, `office`
3. **Лицензию** (если нужно)

