<div align="center">

# 🎲 КУБИК

### Магазин настольных игр (Flask + Microsoft Access)

![Python](https://img.shields.io/badge/Python-3.11+-3776AB?logo=python&logoColor=white)
![Flask](https://img.shields.io/badge/Flask-3.x-000000?logo=flask&logoColor=white)
![MS Access](https://img.shields.io/badge/DB-Microsoft%20Access-A4373A?logo=microsoftaccess&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green)

</div>

---

## 📸 Скриншоты

| Витрина | Аналитика (SQL-отчёты) |
|:---:|:---:|
| ![Витрина](screenshots/01_home.png) | ![Аналитика](screenshots/02_analytics.png) |

<details>
<summary><b>Показать все слайды презентации (10)</b></summary>

| | |
|:---:|:---:|
| <img src='screenshots/slides/slide-01.png' width='340'> | <img src='screenshots/slides/slide-02.png' width='340'> |
| <img src='screenshots/slides/slide-03.png' width='340'> | <img src='screenshots/slides/slide-04.png' width='340'> |
| <img src='screenshots/slides/slide-05.png' width='340'> | <img src='screenshots/slides/slide-06.png' width='340'> |
| <img src='screenshots/slides/slide-07.png' width='340'> | <img src='screenshots/slides/slide-08.png' width='340'> |
| <img src='screenshots/slides/slide-09.png' width='340'> | <img src='screenshots/slides/slide-10.png' width='340'> |

</details>

---

## 📄 Презентация проекта

Готовая презентация о программе (10 слайдов) — [`настольные игры.pdf`](настольные%20игры.pdf) (PDF).
Исходник PowerPoint — `*.pptx` в корне репозитория.

---

## 📖 О проекте

Магазин настольных игр для вечеров с друзьями и семьёй. Пять сущностей, состав заказа, аналитика по издателям и жанрам, складская статистика.

Главный акцент — **база данных**: вся работа с СУБД вынесена в отдельный
слой (`db.py`), а приложение использует соединения таблиц, агрегаты,
группировки, подзапросы и топ-N выборки.

---

## 🗄️ База данных

СУБД — **Microsoft Access** (`НастольныеИгры.mdb`). Таблицы связаны реальными
ограничениями `FOREIGN KEY`.

| Сущность | Ключевые атрибуты |
|---|---|
| **Покупатель** | КодПокупателя (PK), ФИО, Почта, Пароль, Телефон, ДатаРождения |
| **Издатель** | КодИздателя (PK), Название, Страна, Описание |
| **Игра** | КодИгры (PK), КодИздателя (FK), Название, Жанр, Возраст, МинИгроков, МаксИгроков, Цена, Остаток |
| **Заказ** | НомерЗаказа (PK), КодПокупателя (FK), ДатаЗаказа, СпособОплаты, СуммаЗаказа, СтатусЗаказа |
| **ПозицияЗаказа** | КодПозиции (PK), НомерЗаказа (FK), КодИгры (FK), Количество, ЦенаПозиции |

**Связи:**

| Связь | Тип | Пояснение |
|---|---|---|
| Издатель — Игра | 1:N | издатель выпускает много игр |
| Покупатель — Заказ | 1:N | покупатель делает много заказов |
| Заказ — ПозицияЗаказа | 1:N | заказ состоит из позиций |
| Игра — ПозицияЗаказа | 1:N | игра входит в позиции заказов |

---

## 🔍 SQL-запросы

В проекте используются все основные конструкции SQL:

- соединения таблиц (`INNER` / `LEFT JOIN`);
- агрегаты (`SUM`, `COUNT`, `AVG`, `MIN`, `MAX`);
- группировки (`GROUP BY` / `HAVING`);
- топ-N выборки (`TOP N`);
- подзапросы (в т.ч. коррелированные).

Все запросы вынесены в [`db.py`](db.py) (с комментариями) и продублированы
в [`queries.sql`](queries.sql). Все выборки **параметризованы (`?`)** —
защита от SQL-инъекций.

---

## 🛠 Технологии

- **Python 3** + **Flask** — веб-приложение;
- **pyodbc** — доступ к СУБД Microsoft Access;
- **Jinja2** — шаблоны;
- **HTML5 / CSS3 / Vanilla JS** — интерфейс;
- **Microsoft Access** — база данных.

---

## 🚀 Запуск

```bash
pip install -r requirements.txt
python app.py
```

Приложение откроется на `http://127.0.0.1:5006`.

### Доступы для входа

| Роль | Логин | Пароль |
|---|---|---|
| Администратор | `admin@kubik.ru` | `admin777` |
| Клиент | `wizi-banike39@mail.ru` | `222` |

### Пересоздание базы и документации

```bash
python create_db.py     # создаёт НастольныеИгры.mdb с демо-данными
python build_docs.py    # генерирует диаграмму (.mdj) и документацию (.docx)
```

---

## 📂 Структура проекта

```
├── app.py                  # Flask-приложение (маршруты, роли)
├── db.py                   # слой доступа к данным (все SQL-запросы)
├── create_db.py            # создание базы данных Access
├── build_docs.py           # генерация диаграммы и документации
├── queries.sql             # демонстрационные SQL-запросы
├── requirements.txt        # зависимости
├── templates/              # HTML-шаблоны (index, admin, analytics)
├── static/                 # стили и изображения
├── docs/                   # скриншоты
├── НастольныеИгры.mdb               # база данных
├── НастольныеИгры.mdj         # диаграмма классов (StarUML)
└── НастольныеИгры.docx        # документация по предметной области
```

---

<div align="center">

**Учебный проект.** Сделано для демонстрации работы с реляционной базой
данных в веб-приложении.

</div>
