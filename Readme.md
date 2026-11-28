Тут будут размещаться различные макросы для CorelDraw.
<h1>Установка</h1>
Для установки макроса нужно скопировать gms-файл в каталог Draw\GMS, если такого каталога нет - его необходимо создать.<br>
Запускать макросы можно через диспетчер макросов<p>
<img src=Readme\0.png><p>
Либо вы можете создать отдельную кнопку на панели (или пункт в меню) через диалог Параметры->Рабочее пространство->Команды. Там же можно назначить иконку (иконки брать в каталоге с макросом здесь на github).
<h1>Список макросов</h1>
Нажимай на стрелочку, чтобы раскрыть спойлер
<p><details><summary><img src=BannerFrame\1.ico> <h2>BannerFrame</h2><br>Создание рамки для баннеров, разметка люверсов.</summary><p>
<b>Версия CorelDraw:</b> X3 и выше<br>
<img src=Readme\4.png><p>
<img src=Readme\5.png><p>
</details>
<p><details><summary><img src=ColorProbe\1.ico> <h2>ColorProbe</h2><br>Создание цветопроб CMYK.</summary><p>
<b>Версия CorelDraw:</b> X3 и выше. В версиях CorelDraw ниже 17.4 не будет работать пипетка.<p>
<img src=Readme\2.png><p>
Цветопроба создаётся в центре экрана, размер квадрата 50x50 мм. Существует похожий <a href=https://forum.rudtp.ru/threads/coreldraw-makros-analog-color-chart-iz-rasterlink.82638/post-1438863>похожий макрос</a> для построения таблицы по 4 цветам.
</details>
<p><details><summary><img src=ColorScan\1.ico> <h2>ColorScan</h2><br>Построение списка используемых цветов, выделение объектов по цвету. Аналог макроса <a href=https://macromonster.com/product/mikes-colorscan>Mike’s Colorscan</a>.</summary><p>
<b>Версия CorelDraw:</b> X3 и выше<br>
<img src=Readme\8.png><p>
</details>  
<p><details><summary><img src=Marks\1.ico> <h2>Marks</h2><br>Расстановка меток для плоттерной или ручной резки.</summary><p>
<b>Версия CorelDraw:</b> X3 и выше<p>
<img src=Readme\6.png><p><img src=Readme\7.png>
</details>
<p><details><summary><img src=RDWorks\1.ico> <h2>RDWorks</h2><br>Отправка геометрии в RDWorks.</summary><p>
<b>Версия CorelDraw:</b> X3 и выше<p>
Не требует установки RDWorks в каталог CorelDraw. Можно установить RDWorks отдельно и запускать его из разных версий CorelDraw. Макрос берёт путь к программе из параметра реестра "HKEY_LOCAL_MACHINE\SOFTWARE\RDSOFT\ExePath".
</details>
<p><details><summary><img src=SignPack\1.ico> <h2>SignPack</h2><br>Позволяет компоновать круги, правильные треугольники, прямоугольники и шестиугольники. Также создаются оптимальная траектория реза и метки для плоттера.</summary><p>
<b>Версия CorelDraw:</b> X5 и выше. В версиях CorelDraw ниже X7 нужно будет вручную проводить сокращение количества узлов.<p>
<img src=Readme\1.png><p>
<h3>Порядок работы</h3><ol>
<li>Выделить объект для компоновки. Если выделить несколько объектов - они будут объединены в один символ.
<li>Запустить процедуру SignPack\ThisMacroStorage\Start
<li>В появившемя окне указать все необходимые параметры и нажать на пиктограмму нужной фигуры.</ol>
<h3>Параметры</h3><ul>
<ul><li><b>Ширина и высота</b> - размеры листа в миллиметрах.
<li><b>Зазор</b> - расстояние в миллиметрах между фигурами.
<li><b>Поля</b> - Поля для печати в миллиметрах.
<li><b>Верхнее поле</b> - Это поле нужно для прижима листа в плоттере.
<li><b>Метки</b> - создаёт метки для режущего плоттера, также можно задать <b>отступ</b> от меток до компоновки. Кривая будет проименована как "RegMark X00 Y00" - это необходимо для правильной работы плагина от SkyCut.
<li><b>Контур</b> - создаёт траекторию реза в виде отдельных контуров, можно также задать <b>смещение</b> внутрь объекта и <b>скругление</b> углов.
<li><b>Развернуть на 180°</b> - после компоновки все объекты будут развёрнуты на 180 градусов. Эта опция нужна для плагина от SkyCut.
<li><b>Быстрый рез</b> - Создаётся оптимальная траектория реза для компоновки без зазора. Примеры траекторий на анимации ниже</ul>
<p><table>
<tr><td align=center><img src=Readme\0.svg><td align=center><img src=Readme\1.svg>
<tr><td align=center><img src=Readme\2.svg><td align=center><img src=Readme\3.svg>
</table></details>
<p><details><summary><img src=Underfold\1.ico> <h2>Underfold</h2><br>Создание припусков и меток для подворота виниловой плёнки и холстов</summary><p>
<b>Версия CorelDraw:</b> X8 и выше<br>
<h3>Порядок работы</h3><ol>
<li>Выделить растровый объект (поддерживаются растры в RGB, CMYK, Lab и оттенках серого)
<li>Запустить макрос (Underfold.Start), указать ширину подворота в миллиметрах и нажать Ok.</ol>
<img src=Readme\0.webp><p></details>
