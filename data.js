/* =====================================================================
   НАСТРОЙКИ И ДАННЫЕ САЙТА ECOMOTORS (ДЕМО)

   Каталог машин берётся из Google Таблицы (лист «Машины»). Как подключить:
   1. Собрать таблицу: python3 ecomotors-tools/make_table.py → таблица .xlsx
   (у Ecomotors своя таблица: Changan, Qiyuan, Deepal — общую с Roman/Batyr/Auto Scaut не подключать)
   Статусы: «в наличии», «под заказ» (метка «Под заказ · 7–10 дней»), «бронь», «продано».
   В столбце «двигатель» слова «электро» или «гибрид» дают зелёную метку и попадают в фильтр «Электро и гибриды».
   2. Google Таблицы → Файл → Импорт → загрузить этот файл.
   3. Файл → Поделиться → Опубликовать в интернете → лист «Машины» → CSV →
      Опубликовать. Скопировать ссылку и вставить ниже в sheets.cars.
   Правка в таблице появляется на сайте примерно через 5 минут.

   Пока ссылки нет (или таблица не открылась) — сайт показывает машины из
   FALLBACK ниже. Это УСЛОВНЫЕ машины и цены для демо.
   ===================================================================== */
window.RA_CONFIG = {
  sheets: {
    cars: ''  // ← сюда ссылку CSV своей таблицы Ecomotors (пока пусто = машины из списка ниже)
  },

  // WhatsApp цифрами, без +. Сейчас стоит номер разработчика — чтобы на показе заявки
  // реально приходили. Для салона заменить на их номер (WhatsApp в их Instagram: 77051117889).
  // Пусто = WhatsApp откроется с готовым текстом и спросит, кому отправить.
  whatsapp: '77474842590',

  // Страница «Добавить машину» (add.html) для сотрудников салона: фото с телефона → Google Диск,
  // строка → лист «Машины». Сюда — ссылка …/exec скрипта ecomotors-tools/add-car.gs
  // (как подключить — в начале того файла). Пусто = страница в демо-режиме, ничего не сохраняет.
  addUrl: '', // ← сюда ссылку …/exec скрипта своей таблицы (пока пусто = админка в демо-режиме)

  // Телефон салона для кнопки «Позвонить» (из их карточки 2ГИС). Пусто = кнопки нет.
  phone: '+7 705 111 78 89',

  // Кредит в калькуляторе и «≈ … ₸/мес» в карточках.
  // ВНИМАНИЕ: ставка условная, для демо. Настоящую дают банки-партнёры салона.
  credit: { rate: 24, months: [12, 24, 36, 48, 60, 72, 84], defaultMonths: 60, down: 20 },

  // 2ГИС: карточка салона и точка на карте (настоящие, из 2ГИС).
  gis: 'https://2gis.kz/astana/firm/70000001112441995',
  map: { lat: 51.115008, lon: 71.42191 }
};

/* Запасной каталог — копия data/cars.csv. Машины и цены УСЛОВНЫЕ. */
/* Запасной каталог — копия data/cars.csv. Машины и цены УСЛОВНЫЕ (модели — те, что салон продаёт по отзывам и Instagram). */
window.RA_FALLBACK = {
  cars: `
марка,модель,год,пробег_км,цена,кузов,двигатель,коробка,привод,цвет,фото,статус,показывать,старая_цена
Changan,CS55 Plus,2025,0,9500000,кроссовер,1.5 бензин,робот,передний,красный,"https://drive.google.com/file/d/1hGcBl8-qP4qqZ6kvANRfLKPWPnQq9kYQ/view?usp=sharing, https://drive.google.com/file/d/1Ix7L9wnK4dBJQfUwbeweXDHZYfLbhm7-/view?usp=sharing, https://drive.google.com/file/d/1z3OKmKIs3kKwZ5Ut0VDlmVpjvFBRO6Ba/view?usp=sharing",в наличии,да,
Changan,CS75 Plus,2026,0,12490000,кроссовер,1.5 бензин,автомат,передний,серый,img/cars/cs75-new.webp img/cars/cs75-new-2.webp,в наличии,да,
Changan,CS75 Plus,2026,0,13290000,кроссовер,2.0 бензин,автомат,передний,серебристый,img/cars/cs75-silver.webp img/cars/cs75-silver-2.webp,в наличии,да,13990000
Changan,Qiyuan Q07,2026,0,13990000,кроссовер,1.5 гибрид,редуктор,передний,белый,img/cars/q07-white.webp,в наличии,да,
Deepal,S07,2026,0,15990000,кроссовер,1.5 гибрид,редуктор,задний,белый,img/cars/s07-white.webp,в наличии,да,
Deepal,S05,2026,0,12990000,кроссовер,электро,редуктор,задний,голубой,img/cars/s05-blue.webp img/cars/s05-blue-2.webp,под заказ,да,
Deepal,L07,2025,0,14490000,седан,электро,редуктор,задний,белый,img/cars/l07-white.webp img/cars/l07-white-2.webp,под заказ,да,
Deepal,G318,2026,0,21990000,кроссовер,1.5 гибрид,редуктор,полный,серый,img/cars/g318-green.webp img/cars/g318-green-2.webp,под заказ,да,
Changan,Qiyuan A07,2025,0,11490000,седан,электро,редуктор,задний,серебристый,img/cars/a07-silver.webp img/cars/a07-silver-2.webp,под заказ,да,
Changan,UNI-K,2025,0,17490000,кроссовер,2.0 бензин,автомат,полный,серебристый,img/cars/unik-silver.webp,в наличии,да,
Changan,UNI-V,2025,0,11790000,седан,1.5 бензин,робот,передний,белый,img/cars/univ-white.webp img/cars/univ-white-2.webp,бронь,да,
Changan,X5 Plus,2025,0,8990000,кроссовер,1.5 бензин,робот,передний,серый,img/cars/x5-gray.webp,в наличии,да,
Changan,CS35 Plus,2025,0,8290000,кроссовер,1.4 бензин,робот,передний,серый,img/cars/cs35-gray.webp,в наличии,да,
Changan,Alsvin,2025,0,6890000,седан,1.5 бензин,робот,передний,белый,img/cars/alsvin-white.webp img/cars/alsvin-white-2.webp,под заказ,да,
Changan,CS55 Plus,2024,21000,8400000,кроссовер,1.5 бензин,робот,передний,серый,img/cars/cs55-gray.webp img/cars/cs55-gray-2.webp,в наличии,да,
Changan,X5 Plus,2025,0,8590000,кроссовер,1.5 бензин,робот,передний,белый,img/cars/x5-beige.webp,продано,да,
`
};

/* Фото для примера из Wikimedia Commons (обрезаны, чужие номера размыты). Автора и лицензию надо показывать - они в окне машины.
   Когда салон даст свои снимки, заменить и фото, и строки здесь. Формат - файл: [автор, лицензия, страница фото, текст лицензии] */
window.RA_CREDITS = {
  "cs75-new": ["Poprace", "CC0", "https://commons.wikimedia.org/wiki/File:Changan_CS75_Plus_IV_MY2026_IMG01.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "cs75-new-2": ["Poprace", "CC0", "https://commons.wikimedia.org/wiki/File:Changan_CS75_Plus_IV_MY2026_IMG02.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "cs75-silver": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Changan_CS75_Plus_IV_003.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "cs75-silver-2": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Changan_CS75_Plus_IV_002.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "q07-white": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Nevo_Q07_001.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "s07-white": ["Sulthan Naufal", "CC BY 4.0", "https://commons.wikimedia.org/wiki/File:Changan_Deepal_S07_at_GJAW_2025_in_Indonesia.jpg", "https://creativecommons.org/licenses/by/4.0"],
  "s05-blue": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Deepal_S05_001.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "s05-blue-2": ["Matti Blume", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_Deepal_S05,_IAA_Summit_2025,_Munich_(20250908-P1049926).jpg", "https://creativecommons.org/licenses/by-sa/4.0/deed.en"],
  "l07-white": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Deepal_L07_001.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "l07-white-2": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Deepal_L07_002.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "g318-green": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Deepal_G318_001.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "g318-green-2": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Deepal_G318_002.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "a07-silver": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Nevo_A07_003.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "a07-silver-2": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Nevo_A07_004.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "unik-silver": ["Jengtingchen", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_UNI-K_001.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "univ-white": ["Woshifongge2006", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_UNI-V_in_a_residential_parking_area_2.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "univ-white-2": ["Retired electrician", "CC0", "https://commons.wikimedia.org/wiki/File:Moscow,_Changan_Uni-V,_Aug_2025_01.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "x5-gray": ["JustAnotherCarDesigner", "CC0", "https://commons.wikimedia.org/wiki/File:Oshan_X5_Plus_010.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"],
  "cs35-gray": ["Randolph1981", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS35_Plus_parked_at_a_rest_area.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "alsvin-white": ["Jengtingchen", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_Alsvin_II_001.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "alsvin-white-2": ["Jengtingchen", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_Alsvin_II_002.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "cs55-gray": ["Anonymousfox36", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS55_Plus_II_IMG005.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "cs55-gray-2": ["Anonymousfox36", "CC BY-SA 4.0", "https://commons.wikimedia.org/wiki/File:Changan_CS55_Plus_II_IMG006.jpg", "https://creativecommons.org/licenses/by-sa/4.0"],
  "x5-beige": ["Quzhouliulian", "CC0", "https://commons.wikimedia.org/wiki/File:Oshan_X5_Plus_011.jpg", "http://creativecommons.org/publicdomain/zero/1.0/deed.en"]
};
