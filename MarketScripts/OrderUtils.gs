/*
  getMarketByNumber(orderNum) определить площадку по номеру заказа
  getMarketStr(mrktId)        получить название площадки
  getOrderURL(orderNum)       получить ссылку на карточку заказа
  getReadableNumber(orderNum) получить читаемый номер заказа

  getPPbyTrack (tracNum)      определить ПВЗ по трек-номеру
  getPPstr (ppId)             определить ПВЗ по трек-номеру
  getTracURL(tracNum)         получить ссылку на отслеживание по трек-номеру

  addNewOrder(orderNum)       вставить шаблонные строки по номеру заказа

  findOrder(histLine)         найти заказ на вкладке "Активные" по ссылке на строку вкладки "История"
  archiveOrder(orderLine)     перенести заказ в "подвал" на вкладке "Активные"
*/

const mrktAli = 0;
const mrktOzon = 1;
const mrktYandex = 2;
const mrktAvito = 3;
//const mrktWB = 4;

const ppCainiao = 0;
const ppRusPost = 1;
const ppOzon = 2;
const pp5Post = 3;
const ppWaildberries = 4;

function Test() {
  //
  const tr1 = '14082426451522';
  const tr2 = 'LK981840210CN';
  const tr3 = '99990065170281';
  const tr4 = 'LP00855840341464';
  const tr5 = 'RLJ16512038';
  const tr6 = '18044876-0210-1';
  const tr7 = 'LP00855840341464';

  const ppS1 = getPPstr(getPPbyTrack(tr1));
  const ppS2 = getPPstr(getPPbyTrack(tr2));
  const ppS3 = getPPstr(getPPbyTrack(tr3));
  const ppS4 = getPPstr(getPPbyTrack(tr4));
  const ppS5 = getPPstr(getPPbyTrack(tr5));
  const ppS6 = getPPstr(getPPbyTrack(tr6));
  const ppS7 = getPPstr(getPPbyTrack(tr7));

  const tu1 = getTracURL(tr1);
  const tu2 = getTracURL(tr2);
  const tu3 = getTracURL(tr3);
  const tu4 = getTracURL(tr4);
  const tu5 = getTracURL(tr5);
  const tu6 = getTracURL(tr6);
  const tu7 = getTracURL(tr7);

  Logger.log('Трэк-номер [ '+tr1+' ] '+ppS1+' URL <'+tu1+'>');
  Logger.log('Трэк-номер [ '+tr2+' ] '+ppS2+' URL <'+tu2+'>');
  Logger.log('Трэк-номер [ '+tr3+' ] '+ppS3+' URL <'+tu3+'>');
  Logger.log('Трэк-номер [ '+tr4+' ] '+ppS4+' URL <'+tu4+'>');
  Logger.log('Трэк-номер [ '+tr5+' ] '+ppS5+' URL <'+tu5+'>');
  Logger.log('Трэк-номер [ '+tr6+' ] '+ppS6+' URL <'+tu6+'>');
  Logger.log('Трэк-номер [ '+tr7+' ] '+ppS7+' URL <'+tu7+'>');

  return;

  const s = '<table> <tr> <td> <span style="font-weight: 500; color:#f8f8f8; font-size: 0; line-height: 1px; margin: 0"> Заберите Ваш (1) подарок! </span></div> </td> </tr> </table>';
  const ss = between(s, '<span', '/span');

  Logger.log(ss);

  const z1 = '5550677229097566';       // Ali
  const z1_1 = '5550 6772 2909 7566';  // Ali
  const z2 = '18044876-0173';          // Ozon
  const z3 = '60328348611';            // Яндекс
  const z4 = '70000000556005567';      // Avito

  const s1 = getMarketStr(getMarketByNumber(z1));
  const s1_1 = getMarketStr(getMarketByNumber(z1_1));
  const s2 = getMarketStr(getMarketByNumber(z2));
  const s3 = getMarketStr(getMarketByNumber(z3));
  const s4 = getMarketStr(getMarketByNumber(z4));

  const u1 = getOrderURL(z1);
  const u1_1 = getOrderURL(z1_1);
  const u2 = getOrderURL(z2);
  const u3 = getOrderURL(z3);
  const u4 = getOrderURL(z4);

  const r1 = getReadableNumber(z1);
  const r1_1 = getReadableNumber(z1_1);
  const r2 = getReadableNumber(z2);
  const r3 = getReadableNumber(z3);
  const r4 = getReadableNumber(z4);

  Logger.log('Заказ '+z1+' Магазин '+s1+' URL '+u1+' запишем <'+r1+'>');
  Logger.log('Заказ '+z1_1+' Магазин '+s1_1+' URL '+u1_1+' запишем <'+r1_1+'>');
  Logger.log('Заказ '+z2+' Магазин '+s2+' URL '+u2+' запишем <'+r2+'>');
  Logger.log('Заказ '+z3+' Магазин '+s3+' URL '+u3+' запишем <'+r3+'>');
  Logger.log('Заказ '+z4+' Магазин '+s4+' URL '+u4+' запишем <'+r4+'>');
}

function getMarketByNumber(orderNum) {
  // 5551 5791 3251 7566 / 5550677229097566
  // 18044876-0173
  // 60328348611
  // 70000000556005567
  if (orderNum.length == 11) { return mrktYandex }
  else if (orderNum.length == 17) { return mrktAvito }
  else if (~orderNum.indexOf("-")) { return mrktOzon }
  else { return mrktAli }
}

function getMarketStr(mrktId) {
  // Маркеты
  // OZON
  // Ali
  // Яндекс
  // WB
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const vMarkets = ss.getRangeByName('Маркеты').getValues();
  return vMarkets[mrktId][0];
}

function getOrderURL(orderNum) {
  // Делаем ссылку на заказ по номеру
  // https://market.yandex.ru/my/order/57989200259
  // https://www.ozon.ru/my/orderdetails/?order=18044876-0131
  // https://aliexpress.ru/order-list/5550677229097566
  // https://www.avito.ru/orders/70000000556005567?source=orders_list
  // https://fivepost.ru/tracking/?id=99990065057280
  // https://www.pochta.ru/tracking?barcode=14082426451522

  const avitoURL = "www.avito.ru/orders/"
  const avitoPstfx = "?source=orders_list"
  const yandexURL = "market.yandex.ru/my/order/"
  const ozonURL = "www.ozon.ru/my/orderdetails/?order="
  const aliURL = "aliexpress.ru/order-list/"

  var orderURL = "https://";

  switch(getMarketByNumber(orderNum)) {
    case mrktOzon: 
      orderURL += (ozonURL + orderNum);
      break;
    case mrktYandex: 
      orderURL += (yandexURL + orderNum);
      break;
    case mrktAvito:
      orderURL += (avitoURL + orderNum + avitoPstfx);
      break;
    default: // mrktAli
      var ordrNum = orderNum;
      if (~ordrNum.indexOf(' ')) { ordrNum = ordrNum.replace(/\s/g, ''); }
      orderURL += (aliURL + ordrNum);
  }

  return orderURL;
}

function getReadableNumber(orderNum) {
  // 0    4    8    12   16
  // 5551 5791 3251 7566
  // 1804 4876-0173
  // 6032 8348 611
  // 7000 0000 55600 5567
  var readableNum = "'";
  switch(getMarketByNumber(orderNum)) {
    case mrktOzon: 
      readableNum += (orderNum.slice(0, 4) + ' ' + orderNum.slice(4, 13));
      break;
    case mrktYandex: 
      readableNum += (orderNum.slice(0, 4) + ' '
        + orderNum.slice(4, 8) + ' '
        + orderNum.slice(8, 11));
      break;
    case mrktAvito: 
      readableNum += (orderNum.slice(0, 4) + ' '
        + orderNum.slice(4, 8) + ' '
        + orderNum.slice(8, 13) + ' '
        + orderNum.slice(13, 17));
      break;
    default: // mrktAli
      if (~orderNum.indexOf(' ')) { readableNum += orderNum }
      else {
        readableNum += (orderNum.slice(0, 4) + ' '
          + orderNum.slice(4, 8) + ' '
          + orderNum.slice(8, 12) + ' '
          + orderNum.slice(12, 16));
      }
  }

  return readableNum;
}

function getPPbyTrack (tracNum) {
  //
  if (~tracNum.indexOf('-')) return (ppOzon)
  else {
    //
    if (tracNum.length == 16) return (ppWaildberries)
    else if (tracNum.length == 14) {
      var s = tracNum.slice(0, 4);
      if (tracNum.slice(0, 4) == '9999') return (pp5Post)
      else return (ppRusPost);
    }
    else if (tracNum.length == 13) return (ppRusPost)
    else if (tracNum.length == 11) return (ppCainiao)
    var n = tracNum.length;

  }
}

function getPPstr (ppId) {
  //
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const vPP = ss.getRangeByName('ПВЗ').getValues();
  return vPP[ppId][0];
}

function getTracURL(tracNum) {
  //const ppCainiao = 0;
  //const ppRusPost = 2;
  //const ppOzon = 3;
  //const pp5Post = 4;
  //const ppWaildberries = 5;
  // Cainiao : RLJ16512038 - https://global.cainiao.com/newDetail.htm?mailNoList=RLJ16512038
  // Почта : ZS38838845899    - https://www.pochta.ru/tracking?barcode=ZS38838845899
  //                            https://t.17track.net/ru?nums=ZS38838845899
  // Почта : LK985612062CN    - https://www.pochta.ru/tracking?barcode=LK985612062CN
  // Почта : 14082426451522   - https://www.pochta.ru/tracking?barcode=14082426451522
  // OZON  : 18044876-0210-1  - https://tracking.ozon.ru/?track=18044876-0210-1
  // 5Post : 99990065170281   - https://fivepost.ru/tracking/?id=99990065170281
  // WB    : LP00855840341464 - https://global.cainiao.com/newDetail.htm?mailNoList=LP00855840341464
  // WB    : AP00859342394840 - https://global.cainiao.com/newDetail.htm?mailNoList=AP00859342394840

  const postURL = "www.pochta.ru/tracking?barcode"
  const ozonURL = "tracking.ozon.ru/?track"
  const post5URL = "fivepost.ru/tracking/?id="
  const cainiaoURL = "global.cainiao.com/newDetail.htm?mailNoList"

  var tracURL = "https://";

  switch(getPPbyTrack(tracNum)) {
    case ppRusPost:
      tracURL += postURL;
      break;
    case ppOzon: 
      tracURL += ozonURL;
      break;
    case pp5Post: 
      tracURL += post5URL;
      break;
    default: // ppWaildberries, ppCainiao
      tracURL += cainiaoURL;
  }
  return (tracURL += "=" + tracNum);
}

function addNewOrder(orderNum) {
  //
  Logger.log("Добавляем новый заказ с номером <" + orderNum + ">");
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // На вкладку "История" вставляем строку и выставляем дату заказа
  const sOrderHistory = ss.getSheetByName('История');
  sOrderHistory
    .insertRowBefore(3)
    .getRange(3, 3)
    .setNumberFormat("dd.MM.yyyy")
    .setValue(new Date());

  // Опредиляем и выставляем магазин по номеру заказа
  sOrderHistory
    .getRange(3, 2)
    .setValue(getMarketStr(getMarketByNumber(orderNum)));

  var sURL = getOrderURL(orderNum);
  // Формируем ссылку на заказ
  const valueURL = SpreadsheetApp.newRichTextValue()
    .setText("Товар")
    .setLinkUrl(sURL)
    .build();

  // Вставляем ссылку на карточку заказа
  sOrderHistory
    .getRange(3, 10)
    .setRichTextValue(valueURL);

  // На вкладку "Активные" вставляем строки для информации о заказе, объединяем ячейки для изображения товара и выставляем заготовку для ссылки
  const sActiveOrders = ss.getSheetByName('Активные');
  sActiveOrders
    .insertRowsAfter(2, 7)
    .getRange(3, 1, 7)
    .mergeVertically()
    .setHorizontalAlignment('center')
    .setFormula('=IMAGE("")');

  // Сделали ссылку на стоимость
  sActiveOrders
    .getRange(8, 2)
    .setNumberFormat("#,##0.00[$ ₽]")
    .setFormula("='История'!D3");

  // Подчеркнули строку со стоимостью
  sActiveOrders
    .getRange(8, 2, 1, 2)
    .setBorder(null, null, true, null, null, null);

  // Сделали ссылку на дату доставки
  sActiveOrders
    .getRange(5, 2)
    .setNumberFormat(" до d mmmm")
    .setFormula("='История'!E3");

  // Сделали ссылку на страницу заказа
  sActiveOrders
    .getRange(4, 2)
    .setFormula("='История'!J3");

  // Сделали ссылку на трэк-номер
      sActiveOrders
        .getRange(6, 2)
        .setFormula("='История'!G3");

  // Сделали ссылку на площадку
  sActiveOrders
    .getRange(7, 3)
    .setFormula("='История'!B3");

  // Сделали ссылку на ПВЗ
  sActiveOrders
    .getRange(7, 4)
    .setFormula("='История'!I3");

  // Расставили в номере пробелы для читаемости
  var orderNum = getReadableNumber(orderNum);
  sActiveOrders
    .getRange(3, 2)
    .setValue(orderNum);

  // Выделили номер заказа жирным
  sActiveOrders
    .getRange(3, 2)
    .setFontWeight('bold');

  Logger.log("Добавили: Номер заказа [" + orderNum + "] ссылка на заказ (" + sURL + ")");
}

function findOrder(histLine) {
  // histLine - строка заказа на вкладке История
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sActv = ss.getSheetByName('Активные');
  const FrmlaHist = "='История'!J" + histLine;
  const maxRow = ss.getRangeByName('ПолученАктивные').getRow()-6;
  const rActvInfo = sActv.getRange(4, 2, maxRow);
  let RowCnt = 0;
  while (RowCnt < maxRow)
    if (rActvInfo.offset(RowCnt, 0, 1, 1).getFormula() == FrmlaHist) {
      RowCnt += 4;
      Logger.log('На листе "Активные" Нашли на строке ' + RowCnt);
      return RowCnt;
    } else RowCnt += 7;
  Logger.log('Не нашли на ссылку на строку ' + histLine);
  return -1;
}

function archiveOrder(orderLine) {
  // orderLine - первая строка заказа на вкладке Активные
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const arcLine = ss.getRangeByName('ПолученАктивные').getRow()+1;
  Logger.log('На листе "Активные" со строки ' + orderLine + ' перемещаем на строку ' + arcLine);
  const sActv = ss.getSheetByName('Активные');
  sActv.insertRowsBefore(arcLine, 7);
  sActv
    .getRange(orderLine, 1, 7, 15)
    .moveTo(sActv.getRange(arcLine, 1));
  Logger.log('Переместили. Удаляем старые строки c ' + orderLine);
  sActv.deleteRows(orderLine, 7);
  Logger.log('Полученый заказ сархивирован.');
}
