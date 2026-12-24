var SEC_ID = '1lvJxs-3pbQodK7uCYaSDdnZsrX-v5vgvx52qbe5v_aA';
var SEC_TAB = 'POINT TABLE';

function setupSecond() {
  var c = SpreadsheetApp.openById(NEW_ID).getSheetByName('CONTROL');
    c.getRange('A13').insertCheckboxes().setValue(false);
      c.getRange('B13').setValue('TICK TO UPDATE FROM POINT TABLE 2').setFontWeight('bold');
        c.getRange('C13').setValue('Ready');
        }

        function secRead() {
          var book = SpreadsheetApp.openById(SEC_ID);
            var sh = book.getSheetByName(SEC_TAB) || book.getSheets()[0];
              return parseTable(sh);
              }

              function clearSecondLog() {
                var lg = SpreadsheetApp.openById(NEW_ID).getSheetByName('LOG 2');
                  if (!lg) return;
                    var n = lg.getLastRow() - 1;
                      if (n > 0) lg.getRange(2, 1, n, 5).clearContent();
                      }

                      function secondUpdate() {
                        var lock = LockService.getScriptLock();
                          lock.waitLock(30000);
                            try {
                                var ss = SpreadsheetApp.openById(NEW_ID);
                                    var props = PropertiesService.getScriptProperties();
                                        var src = secRead();
                                            var td = src.td;
                                                if (src.hash == props.getProperty('SECOND_HASH')) {
                                                      return 'Skipped - this point table was already added';
                                                          }
                                                              var day = dayLabel();
                                                                  var now = new Date().getTime();
                                                                      var tstr = Utilities.formatDate(new Date(), TZ, 'HH:mm');
                                                                          var i, k;

                                                                              var ds = ss.getSheetByName('SECOND DATA');
                                                                                  if (!ds) {
                                                                                        ds = ss.insertSheet('SECOND DATA');
                                                                                              ds.hideSheet();
                                                                                                  }
                                                                                                      var prev = Object.create(null);
                                                                                                          var dl = ds.getLastRow();
                                                                                                              if (dl > 1) {
                                                                                                                    var dd = ds.getRange(2, 1, dl - 1, 3).getValues();
                                                                                                                          for (i = 0; i < dd.length; i++) {
                                                                                                                                  if (String(dd[i][0]) == day) prev[String(dd[i][1])] = Number(dd[i][2]) || 0;
                                                                                                                                        }
                                                                                                                                            }

                                                                                                                                                var s = ss.getSheetByName('OVERALL RANKING');
                                                                                                                                                    var rows = loadRanking(s);
                                                                                                                                                        var ix = buildIndex(rows);

                                                                                                                                                            var logNew = [];
                                                                                                                                                                var changed = 0;
                                                                                                                                                                    for (k in td) {
                                                                                                                                                                          var delta = td[k].p - (prev[k] || 0);
                                                                                                                                                                                var j = findIn(ix, k, td[k].name);
                                                                                                                                                                                      if (j < 0) {
                                                                                                                                                                                              rows.push([td[k].name, delta, 0, k, delta, day, delta > 0 ? now : 0, rows.length]);
                                                                                                                                                                                                      j = rows.length - 1;
                                                                                                                                                                                                              ix.k[k] = j;
                                                                                                                                                                                                                      ix.s[skel(td[k].name)] = j;
                                                                                                                                                                                                                            } else if (delta != 0) {
                                                                                                                                                                                                                                    var r = rows[j];
                                                                                                                                                                                                                                            r[1] += delta;
                                                                                                                                                                                                                                                    r[4] += delta;
                                                                                                                                                                                                                                                            r[6] = now;
                                                                                                                                                                                                                                                                  } else {
                                                                                                                                                                                                                                                                          continue;
                                                                                                                                                                                                                                                                                }
                                                                                                                                                                                                                                                                                      if (delta != 0) {
                                                                                                                                                                                                                                                                                              changed++;
                                                                                                                                                                                                                                                                                                      logNew.push([day, tstr, rows[j][0], delta, rows[j][1]]);
                                                                                                                                                                                                                                                                                                            }
                                                                                                                                                                                                                                                                                                                }
                                                                                                                                                                                                                                                                                                                    writeRanking(s, rows);

                                                                                                                                                                                                                                                                                                                        if (logNew.length > 0) {
                                                                                                                                                                                                                                                                                                                              var lg = ss.getSheetByName('LOG 2');
                                                                                                                                                                                                                                                                                                                                    if (!lg) {
                                                                                                                                                                                                                                                                                                                                            lg = ss.insertSheet('LOG 2');
                                                                                                                                                                                                                                                                                                                                                    lg.getRange('A1:E1').setValues([['DAY', 'TIME', 'TEAM', 'POINTS ADDED', 'TOTAL']]).setFontWeight('bold');
                                                                                                                                                                                                                                                                                                                                                            lg.setFrozenRows(1);
                                                                                                                                                                                                                                                                                                                                                                    lg.setColumnWidth(3, 250);
                                                                                                                                                                                                                                                                                                                                                                          }
                                                                                                                                                                                                                                                                                                                                                                                var lr = lg.getLastRow() + 1;
                                                                                                                                                                                                                                                                                                                                                                                      var need = lr + logNew.length - 1;
                                                                                                                                                                                                                                                                                                                                                                                            if (lg.getMaxRows() < need) lg.insertRowsAfter(lg.getMaxRows(), need - lg.getMaxRows());
                                                                                                                                                                                                                                                                                                                                                                                                  lg.getRange(lr, 1, logNew.length, 2).setNumberFormat('@');
                                                                                                                                                                                                                                                                                                                                                                                                        lg.getRange(lr, 1, logNew.length, 5).setValues(logNew);
                                                                                                                                                                                                                                                                                                                                                                                                            }

                                                                                                                                                                                                                                                                                                                                                                                                                var saved = [['DAY', 'KEY', 'POINTS']];
                                                                                                                                                                                                                                                                                                                                                                                                                    for (k in td) saved.push([day, k, td[k].p]);
                                                                                                                                                                                                                                                                                                                                                                                                                        ds.clearContents();
                                                                                                                                                                                                                                                                                                                                                                                                                            if (ds.getMaxRows() < saved.length) ds.insertRowsAfter(ds.getMaxRows(), saved.length - ds.getMaxRows());
                                                                                                                                                                                                                                                                                                                                                                                                                                ds.getRange(2, 1, saved.length - 1, 2).setNumberFormat('@');
                                                                                                                                                                                                                                                                                                                                                                                                                                    ds.getRange(1, 1, saved.length, 3).setValues(saved);

                                                                                                                                                                                                                                                                                                                                                                                                                                        props.setProperty('SECOND_HASH', src.hash);
                                                                                                                                                                                                                                                                                                                                                                                                                                            return 'Done ' + day + ' - table 2: ' + changed + ' teams changed';
                                                                                                                                                                                                                                                                                                                                                                                                                                              } finally {
                                                                                                                                                                                                                                                                                                                                                                                                                                                  lock.releaseLock();
                                                                                                                                                                                                                                                                                                                                                                                                                                                    }
                                                                                                                                                                                                                                                                                                                                                                                                                                                    }