/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */
define([
    'core',
    'common/main/lib/elixir-local/PrintDefaults',
    'common/main/lib/elixir-local/PrintMode'
], function (core, PrintDefaults, PrintMode) {
    'use strict';

    SSE.Controllers.Print = Backbone.Controller.extend(_.extend({
        views: [
            'MainSettingsPrint',
            'PrintWithPreview'
        ],

        initialize: function() {
            this._currentPrintType = Asc.c_oAscPrintType.ActiveSheets;

            this.adjPrintParams = new Asc.asc_CAdjustPrint();
            this.adjPrintParams.asc_setPrintType(this._currentPrintType);

            this._state = {
                firstPrintPage: 0,
                shouldUpdateCmbPrinter: false, 
                currentPrinter: null,
                printersList: []
            };

            this._changedProps = null;
            this._storedProps = [];
            this._smartPending = {};
            this._originalPageSettings = null;

            this._margins = [];

            this._navigationPreview = {
                pageCount: false,
                currentPage: 0
            };

            this._isPreviewVisible = false;
            this._isPreviewPreparing = false;
            this._previewUpdatePending = false;
            this._previewPrepareTimer = null;
            this._previewPrepareFrame = null;
            this.isZoomedToPage = true;

            this.addListeners({
                'PrintWithPreview': {
                    'show': _.bind(this.onShowMainSettingsPrint, this),
                    'render:after': _.bind(this.onAfterRender, this),
                    'changerange': _.bind(this.onChangeRange, this, false),
                    'openheader': _.bind(this.onOpenHeaderSettings, this),
                },
                'PrintSettings': {
                    'changerange': _.bind(this.onChangeRange, this, true)
                }
            });
            Common.NotificationCenter.on('print', _.bind(this.openPrintSettings, this, 'print'));
            Common.NotificationCenter.on('download:settings', _.bind(this.openPrintSettings, this, 'download'));
            Common.NotificationCenter.on('export:to', _.bind(this.openPrintSettings, this, 'export'));
            Common.NotificationCenter.on('script:loaded', _.bind(this.onPostLoadComplete, this));
        },

        onLaunch: function() {
        },

        onPostLoadComplete: function() {
            this.views = this.getApplication().getClasseRefs('view', ['PrintWithPreview']);
            this.printSettings = this.createView('PrintWithPreview');
            this.setMode(this.mode);
        },

        onAfterRender: function(view) {
            var me = this;
            this.printSettings.menu.on('menu:hide', _.bind(this.onHidePrintMenu, this));
            this.printSettings.cmbSheet.on('selected', _.bind(function (combo, record) {
                this.comboSheetsChange(this.printSettings, combo, record);
                if (this._isPreviewVisible) {
                    this.notUpdateSheetSettings = true;
                    this.updatePrintRenderContainerSize();
                    this.api.asc_drawPrintPreview(undefined, record.value);
                    this.printSettings.printScroller && this.printSettings.printScroller.update();
                }
            }, this));
            this.printSettings.btnPrintSystemDialog.on('click', _.bind(this.querySavePrintSettings, this, 'print', true));
            this.printSettings.btnsSave.forEach(function (btn) {
                btn.on('click', _.bind(me.querySavePrintSettings, me, 'save', false));
            });
            this.printSettings.btnsPrint.forEach(function (btn) {
                btn.on('click', _.bind(me.querySavePrintSettings, me, 'print', false));
            });
            if (this.mode.isDesktopApp || this.mode.isElixirLocal) {
                this.printSettings.btnsPrintPDF.forEach(function (btn) {
                    btn.on('click', _.bind(me.querySavePrintSettings, me, 'print-pdf', false));
                });
            }
            this.printSettings.btnPrevPage.on('click', _.bind(this.onChangePreviewPage, this, false));
            this.printSettings.btnNextPage.on('click', _.bind(this.onChangePreviewPage, this, true));
            this.printSettings.btnZoomToPage.on('click', _.bind(this.onClickZoomToPageButton, this));
            this.printSettings.btnZoomToPage.updateHint(this.txtZoomToPage);
            this.printSettings.txtNumberPage.on({
                'keypress:after':  _.bind(this.onKeypressPageNumber, this),
                'keyup:after': _.bind(this.onKeyupPageNumber, this)
            });
            this.printSettings.txtNumberPage.cmpEl.find('input').on('blur', _.bind(this.onBlurPageNumber, this));
            this.printSettings.chIgnorePrintArea.on('change', _.bind(this.updatePreview, this, true));

            this.fillComponents(this.printSettings);
            this.registerControlEvents(this.printSettings);


            Common.NotificationCenter.on('window:resize', _.bind(function () {
                if (this._isPreviewVisible) {
                    this.notUpdateSheetSettings = true;
                    this.updatePrintRenderContainerSize();
                    this.api.asc_drawPrintPreview(this._navigationPreview.currentPage);
                    this.printSettings.printScroller && this.printSettings.printScroller.update();
                }
            }, this));
            Common.NotificationCenter.on('margins:update', _.bind(this.onUpdateLastCustomMargins, this));

            this.printSettings.$previewBox[0].addEventListener('wheel', _.bind(this.onPreviewWheel, this), {passive: false});
        },

        setMode: function (mode) {
            this.mode = mode;
            this.printSettings && this.printSettings.setMode(mode);
        },

        setApi: function(o) {
            this.api = o;
            this.api.asc_registerCallback('asc_onSheetsChanged', _.bind(this.updateSheetsInfo, this));
            this.api.asc_registerCallback('asc_onPrintPreviewSheetChanged', _.bind(this.onApiChangePreviewSheet, this));
            this.api.asc_registerCallback('asc_onPrintPreviewPageChanged', _.bind(this.onApiChangePreviewPage, this));
            this.api.asc_registerCallback('asc_onPrintPreviewSheetDataChanged', _.bind(this.onApiPreviewSheetDataChanged, this));

            return this;
        },

        updateSheetsInfo: function() {
            if (this.printSettings && this.printSettings.isVisible()) {
                this.updateSettings(this.printSettings);
            } else {
                this.isFillSheets = false;
            }
        },

        resetSheets: function (panel) {
            var wc = this.api.asc_getWorksheetsCount(), i = -1;
            var items = [];

            var rangeRecord = panel.cmbRange.getSelectedRecord(),
                rangeValue = rangeRecord && rangeRecord.value,
                selectedTabs = SSE.getController('Statusbar').getSelectTabs();
            while (++i < wc) {
                if (!this.api.asc_isWorksheetHidden(i)) {
                    if ((rangeRecord && rangeValue !== Asc.c_oAscPrintType.ActiveSheets) || selectedTabs.indexOf(i) !== -1) {
                        items.push({
                            displayValue: this.api.asc_getWorksheetName(i),
                            value: i
                        });
                        if (!this._changedProps[i]) {
                            this._changedProps[i] = this.api.asc_getPageOptions(i, true, true);
                            panel === this.printSettings && this.applySmartDefaults(i);
                        }
                    }
                }
            }

            panel.cmbSheet.store.reset(items);
        },

        updateSettings: function(panel) {
            this.resetSheets(panel);
            var item = panel.cmbSheet.store.findWhere({value: panel.cmbSheet.getValue()}) ||
                panel.cmbSheet.store.findWhere({value: this.api.asc_getActiveWorksheetIndex()});
            if (item) {
                panel.cmbSheet.setValue(item.get('value'));
                panel.updateActiveSheet && panel.updateActiveSheet(item.get('displayValue'));
            }
        },

        comboSheetsChange: function(panel, combo, record) {
            var currentSheet = record.value;
            this.fillPageOptions(panel, this._changedProps[currentSheet] ? this._changedProps[currentSheet] : this.api.asc_getPageOptions(currentSheet, true), currentSheet);
        },

        fillPageOptions: function(panel, props, sheet) {
            var opt = props.asc_getPageSetup();
            this._originalPageSettings = opt;

            var w = opt.asc_getWidth();
            var h = opt.asc_getHeight();
            if ( panel.setOriginalPageSize )
                panel.setOriginalPageSize(w, h);

            var store = panel.cmbPaperSize.store;
            let item = null;
            for (var i=0; i<store.length; i++) {
                var rec = store.at(i),
                    size = rec.get('size'),
                    pagewidth = size[0],
                    pageheight = size[1];
                if (Math.abs(pagewidth - w) < 0.1 && Math.abs(pageheight - h) < 0.1) {
                    item = rec;
                    break;
                }
            }
            if (item)
                panel.cmbPaperSize.setValue(item.get('value'));
            else {
                if (panel.$el.prop('id') === 'panel-print') {
                    panel.cmbPaperSize.setValue(undefined, [this.txtCustom,
                        parseFloat(Common.Utils.Metric.fnRecalcFromMM(w).toFixed(2)),
                        parseFloat(Common.Utils.Metric.fnRecalcFromMM(h).toFixed(2)),
                        Common.Utils.Metric.getCurrentMetricName()]);
                } else {
                    panel.cmbPaperSize.setValue(this.txtCustom + ' (' + parseFloat(Common.Utils.Metric.fnRecalcFromMM(w).toFixed(2)) + Common.Utils.Metric.getCurrentMetricName() + ' x ' +
                        parseFloat(Common.Utils.Metric.fnRecalcFromMM(h).toFixed(2)) + Common.Utils.Metric.getCurrentMetricName() + ')');
                }
            }

            this.fitWidth = opt.asc_getFitToWidth();
            this.fitHeight = opt.asc_getFitToHeight();
            this.fitScale = opt.asc_getScale();
            this.setScaling(panel, this.fitWidth, this.fitHeight, this.fitScale);

            this._state.pgorient = opt.asc_getOrientation();
            item = panel.cmbPaperOrientation.store.findWhere({ value: 'auto' });
            !item && (item = panel.cmbPaperOrientation.store.findWhere({ value: this._state.pgorient }));
            // a sideways page chosen by the smart defaults is shown as such, not as "automatic"
            if (this._smartPending && this._smartPending[sheet] && this._smartPending[sheet].orientation)
                item = panel.cmbPaperOrientation.store.findWhere({ value: this._state.pgorient }) || item;
            item && panel.cmbPaperOrientation.setValue(item.get('value'));

            if (panel.spnFirstPage) {
                value = opt.asc_getFirstPageNumber();
                panel.spnFirstPage.setValue(value ? value : 1, true);
            }

            opt = props.asc_getPageMargins();
            this._margins[sheet] = opt;
            this.setMargins(panel, opt);

            panel.chPrintGrid.setValue(props.asc_getGridLines(), true);
            panel.chPrintRows.setValue(props.asc_getHeadings(), true);

            var value = props.asc_getPrintTitlesHeight();
            panel.txtRangeTop.setValue((value) ? value : '');
            this._noApply = true;
            panel.txtRangeTop.checkValidate();
            this._noApply = false;
            panel.dataRangeTop = value;

            value = props.asc_getPrintTitlesWidth();
            panel.txtRangeLeft.setValue((value) ? value : '');
            this._noApply = true;
            panel.txtRangeLeft.checkValidate();
            this._noApply = false;
            panel.dataRangeLeft = value;

            value = (this.api.asc_getActiveWorksheetIndex()==sheet);
            if (panel.btnPresetsTop.menu.items[0].value == 'select') {
                panel.btnPresetsTop.menu.items[0].setVisible(value);
                panel.txtRangeTop.setBtnDisabled && panel.txtRangeTop.setBtnDisabled(!value);
            }
            if (panel.btnPresetsLeft.menu.items[0].value == 'select') {
                panel.btnPresetsLeft.menu.items[0].setVisible(value);
                panel.txtRangeLeft.setBtnDisabled && panel.txtRangeLeft.setBtnDisabled(!value);
            }

            panel.btnPresetsTop.menu.items[panel.btnPresetsTop.menu.items[0].value == 'frozen' ? 0 : 1].setDisabled(!this.api.asc_getPrintTitlesRange(Asc.c_oAscPrintTitlesRangeType.frozen, false, sheet));
            panel.btnPresetsLeft.menu.items[panel.btnPresetsLeft.menu.items[0].value == 'frozen' ? 0 : 1].setDisabled(!this.api.asc_getPrintTitlesRange(Asc.c_oAscPrintTitlesRangeType.frozen, true, sheet));
        },

        fillPrintOptions: function(props, isDlg) {
            var menu = isDlg ? this.printSettingsDlg : this.printSettings;
            menu.setRange(props.asc_getPrintType());
            menu.setIgnorePrintArea(!!props.asc_getIgnorePrintArea());
            this.onChangeRange(isDlg);
        },

        onChangeRange: function(isDlg) {
            var menu = isDlg ? this.printSettingsDlg : this.printSettings,
                printtype = menu.getRange();
            this.resetSheets(menu);
            if (!isDlg) this.updateSheetsList(menu);
            var store = menu.cmbSheet.store,
                item = (printtype !== Asc.c_oAscPrintType.EntireWorkbook) ? store.findWhere({value: this.api.asc_getActiveWorksheetIndex()}) : store.at(0);
            if (item) {
                menu.cmbSheet.setValue(item.get('value'));
                this.comboSheetsChange(menu, menu.cmbSheet, item.toJSON());
            }
            menu.cmbSheet.setDisabled(printtype === Asc.c_oAscPrintType.Selection || printtype === Asc.c_oAscPrintType.ActiveSheets && menu.cmbSheet.store.length < 2);
            menu.chIgnorePrintArea.setDisabled(printtype == Asc.c_oAscPrintType.Selection);

            if (!isDlg) {
                this.updatePreview(true);
            }
        },

        getPageOptions: function(panel, sheet, firstPageChanged) {
            var props = this._changedProps[sheet] ? this._changedProps[sheet] : new Asc.asc_CPageOptions();
            props.asc_setGridLines(panel.chPrintGrid.getValue()==='checked');
            props.asc_setHeadings(panel.chPrintRows.getValue()==='checked');

            var opt = this._changedProps[sheet] ? this._changedProps[sheet].asc_getPageSetup() : new Asc.asc_CPageSetup();
            opt.asc_setOrientation(this._state.pgorient == '-' ? undefined : this._state.pgorient);

            var pagew, pageh;
            const cmbPaperSizeRecord = panel.cmbPaperSize.getSelectedRecord();
            if(cmbPaperSizeRecord) {
                pagew = cmbPaperSizeRecord.size[0];
                pageh = cmbPaperSizeRecord.size[1];
            } else {
                pagew = panel.getOriginalPageSize().w;
                pageh = panel.getOriginalPageSize().h;
            }

            opt.asc_setWidth(pagew ? pagew : (this._originalPageSettings ? this._originalPageSettings.asc_getWidth() : undefined));
            opt.asc_setHeight(pageh? pageh : (this._originalPageSettings ? this._originalPageSettings.asc_getHeight() : undefined));

            var value = panel.cmbLayout.getValue();
            if (value !== 4) {
                var fitToWidth = (value==1 || value==2) ? 1 : 0,
                    fitToHeight = (value==1 || value==3) ? 1 : 0;
                opt.asc_setFitToWidth(fitToWidth);
                opt.asc_setFitToHeight(fitToHeight);
                !fitToWidth && !fitToHeight && opt.asc_setScale(100);
                this.setScaling(panel, fitToWidth, fitToHeight, 100);
            } else {
                opt.asc_setFitToWidth(this.fitWidth);
                opt.asc_setFitToHeight(this.fitHeight);
                opt.asc_setScale(this.fitScale);
            }

            // A sheet without a first page number keeps none until the spinner is edited: the 1 the panel
            // shows is only a default. Setting it would start the page numbers of the sheet again at 1, where
            // a workbook from ODS numbers its pages on from the sheet before. A first page number of 0 counts
            // as none, as in sdkjs (the panel shows it as 1 too).
            var firstPageSet = !!(this._originalPageSettings && this._originalPageSettings.asc_getFirstPageNumber());
            if (panel.spnFirstPage && (firstPageChanged || firstPageSet || !!opt.asc_getFirstPageNumber())) {
                opt.asc_setFirstPageNumber(panel.spnFirstPage.getNumberValue());
            }

            if (!this._changedProps[sheet]) {
                props.asc_setPageSetup(opt);
            }

            opt = this._changedProps[sheet] ? this._changedProps[sheet].asc_getPageMargins() : new Asc.asc_CPageMargins();
            var record = panel.cmbPaperMargins.getSelectedRecord();
            if (record && record.size) {
                value = record.size;
                opt.asc_setTop(value[0]);
                opt.asc_setLeft(value[1]);
                opt.asc_setBottom(value[2]);
                opt.asc_setRight(value[3]);
            } else {
                opt.asc_setTop(this._margins[sheet].asc_getTop());
                opt.asc_setLeft(this._margins[sheet].asc_getLeft());
                opt.asc_setBottom(this._margins[sheet].asc_getBottom());
                opt.asc_setRight(this._margins[sheet].asc_getRight());
            }

            if (!this._changedProps[sheet]) {
                props.asc_setPageMargins(opt);
            }

            var check = this.api.asc_checkDataRange(Asc.c_oAscSelectionDialogType.PrintTitles, panel.txtRangeTop.getValue(), false) !== Asc.c_oAscError.ID.DataRangeError;
            props.asc_setPrintTitlesHeight(check ? panel.txtRangeTop.getValue() : panel.dataRangeTop);

            check = this.api.asc_checkDataRange(Asc.c_oAscSelectionDialogType.PrintTitles, panel.txtRangeLeft.getValue(), false) !== Asc.c_oAscError.ID.DataRangeError;
            props.asc_setPrintTitlesWidth(check ? panel.txtRangeLeft.getValue() : panel.dataRangeLeft);

            return props;
        },

        // Smart defaults (see applySmartDefaults) belong to this print run only: unless the sheet was changed by the user
        // or the panel's own Save was pressed, the document keeps the page setup it had.
        savePageOptions: function(panel, includeSmartDefaults) {
            var map = this._changedProps;
            if (!includeSmartDefaults && this._smartPending && this._storedProps) {
                map = this._changedProps.slice();
                for (var key in this._smartPending) {
                    if (this._storedProps[key]) map[key] = this._storedProps[key];
                }
            }
            this.api.asc_savePagePrintOptions(map);
            Common.NotificationCenter.trigger('page:settings');
        },

        showPreparingPreview: function () {
            // #92: visible feedback while the deferred preview calculation runs.
            var panel = this.printSettings;
            panel.$previewBox.addClass('hidden');
            panel.$previewEmpty.removeClass('hidden').children('div').text(panel.txtPreparingPreview);
            if (this.mode && this.mode.isElixirLocal) {
                panel.btnsPrint.concat(panel.btnsPrintPDF || []).forEach(function (btn) { btn.setDisabled(true); });
            }
            this._previewButtonsDisabled = true;
        },

        onShowMainSettingsPrint: function() {
            // one panel, two entry points (File > Print / File > Export as PDF)
            if (this.mode && this.mode.isElixirLocal)
                PrintMode.apply(this.printSettings, PrintMode.consume(Common.Utils.InternalSettings), {print: this.printSettings.txtPrint, exportPdf: this.printSettings.txtExportPdf});
            var me = this;
            this._changedProps = [];
            this._storedProps = [];
            this._smartPending = {};
            this._rangeInfo = null;
            this._checkedSheets = {};           // "Choose sheets": all ticked initially
            this.printSettings.$previewBox.removeClass('hidden');

            this.onUpdateLastCustomMargins(this._lastMargins, this.printSettings);

            if (!this.isFillSheets) {
                this.isFillSheets = true;
                this.updateSettings(this.printSettings);
            } else {
                this.resetSheets(this.printSettings);
            }
            this.adjPrintParams.asc_setPageOptionsMap(this._changedProps);

            // several grouped tabs: the "active sheet" choice becomes "Selected sheets (N)" and prints exactly those tabs
            this.printSettings.updateRangeLabels(SSE.getController('Statusbar').getSelectTabs().length);
            // #92: Excel defaults to active sheets; adjPrintParams keeps the user's session choice.
            this.fillPrintOptions(this.adjPrintParams, false);
            this.adjPrintParams.asc_setActiveSheetsArray(this.getActiveSheetsArray(this.printSettings));

            this._isPreviewVisible = true;
            this._isPreviewPreparing = true;
            this.showPreparingPreview();
            // #92: let the panel paint before the synchronous print preview calculation.
            this._previewPrepareFrame = requestAnimationFrame(function () {
                me._previewPrepareFrame = null;
                me._previewPrepareTimer = setTimeout(function () {
                    me._previewPrepareTimer = null;
                    if (!me._isPreviewVisible) {
                        me._isPreviewPreparing = false;
                        return;
                    }

                    me.adjPrintParams.asc_setPrintType(me.printSettings.getRange());
                    me.adjPrintParams.asc_setIgnorePrintArea(me.printSettings.getIgnorePrintArea());
                    me.adjPrintParams.asc_setActiveSheetsArray(me.getActiveSheetsArray(me.printSettings));
                    var opts = new Asc.asc_CDownloadOptions(null, Common.Utils.isChrome || Common.Utils.isOpera || Common.Utils.isGecko && Common.Utils.firefoxVersion>86);
                    opts.asc_setAdvancedOptions(me.adjPrintParams);
                    var pageCount = me.api.asc_initPrintPreview('print-preview', opts);

                    pageCount = me.showPreviewState(pageCount);
                    if (me._previewButtonsDisabled) {
                        me._previewButtonsDisabled = false;
                        if (me.mode && me.mode.isElixirLocal) {
                            me.printSettings.btnsPrint.concat(me.printSettings.btnsPrintPDF || []).forEach(function (btn) { btn.setDisabled(!pageCount); });
                        }
                    }
                    if (!!pageCount) {
                        me.updateNavigationButtons(0, pageCount);
                        me.printSettings.txtNumberPage.checkValidate();
                    }
                    me._isPreviewPreparing = false;
                    if (me._previewUpdatePending) {
                        me._previewUpdatePending = false;
                        me.updatePreview();
                    } else if (!!pageCount) {
                        me.updatePreview();
                    }
                }, 0);
            });

            if(this._state.shouldUpdateCmbPrinter) {
                this.updateCmbPrinter();      
            }
        },

        openPrintSettings: function(type, cmp, format, asUrl, wopiPath) {
            if (this.printSettingsDlg && this.printSettingsDlg.isVisible()) {
                asUrl && Common.NotificationCenter.trigger('download:cancel');
                return;
            }

            if (this.api) {
                Common.UI.Menu.Manager.hideAll();
                this.asUrl = asUrl;
                this.downloadFormat = format;
                this.downloadWopiPath = wopiPath;
                this.printSettingsDlg = (new SSE.Views.PrintSettings({
                    type: type,
                    handler: _.bind(this.resultPrintSettings,this),
                    afterrender: _.bind(function() {
                        this._changedProps = [];
                        this.onUpdateLastCustomMargins(this._lastMargins, this.printSettingsDlg);
                        this.updateSettings(this.printSettingsDlg);
                        this.printSettingsDlg.cmbSheet.on('selected', _.bind(this.comboSheetsChange, this, this.printSettingsDlg));
                        this.fillComponents(this.printSettingsDlg, true);
                        this.fillPrintOptions(this.adjPrintParams, true);
                        this.registerControlEvents(this.printSettingsDlg);
                    },this)
                }));
                this.printSettingsDlg.show();
            }
        },

        findPagePreset: function (panel, w, h) {
            var width = (w<h) ? w : h,
                height = (w<h) ? h : w;
            var store = panel.cmbPaperSize.store,
                item = null;
            for (var i=0; i<store.length-1; i++) {
                var rec = store.at(i),
                    size = rec.get('size'),
                    pagewidth = size[0],
                    pageheight = size[1];
                if (Math.abs(pagewidth - width) < 0.1 && Math.abs(pageheight - height) < 0.1) {
                    item = rec;
                    break;
                }
            }
            return item ? item.get('caption') : undefined;
        },

        resultPrintSettings: function(result, value) {
            var view = SSE.getController('Toolbar').getView('Toolbar');
            if (result == 'ok') {
                this.savePageOptions(this.printSettingsDlg);

                var printtype = this.printSettingsDlg.getRange();
                this.adjPrintParams.asc_setPrintType(printtype);
                this.adjPrintParams.asc_setPageOptionsMap(this._changedProps);
                this.adjPrintParams.asc_setIgnorePrintArea(this.printSettingsDlg.getIgnorePrintArea());
                this.adjPrintParams.asc_setActiveSheetsArray(printtype === Asc.c_oAscPrintType.Selection || printtype === Asc.c_oAscPrintType.ActiveSheets ? SSE.getController('Statusbar').getSelectTabs() : null);
                var pageFrom = this.printSettingsDlg.getPagesFrom(),
                    pageTo = this.printSettingsDlg.getPagesTo();
                if (pageFrom > pageTo) {
                    var t = pageFrom;
                    pageFrom = pageTo;
                    pageTo = t;
                }
                this.adjPrintParams.asc_setStartPageIndex(pageFrom > 0 ? pageFrom - 1 : null);
                this.adjPrintParams.asc_setEndPageIndex(pageTo > 0 ? pageTo - 1 : null);

                var sheetIndex = printtype === Asc.c_oAscPrintType.EntireWorkbook ? 0 : this.api.asc_getActiveWorksheetIndex(),
                    props = this._changedProps[sheetIndex] || this.api.asc_getPageOptions(sheetIndex),
                    pageSetup = props.asc_getPageSetup(),
                    size = [pageSetup.asc_getWidth(), pageSetup.asc_getHeight()],
                    orientation = pageSetup.asc_getOrientation();
                this.adjPrintParams.asc_setNativeOptions({
                    paperSize: {
                        w: size[0],
                        h: size[1],
                        preset: this.findPagePreset(this.printSettingsDlg, size[0], size[1])
                    },
                    paperOrientation: !orientation ? 'portrait' : 'landscape'
                });

                if ( this.printSettingsDlg.type=='print' ) {
                    var opts = new Asc.asc_CDownloadOptions(null, Common.Utils.isChrome || Common.Utils.isOpera || Common.Utils.isGecko && Common.Utils.firefoxVersion>86);
                    opts.asc_setAdvancedOptions(this.adjPrintParams);
                    this.api.asc_Print(opts);
                } else {
                    var opts = new Asc.asc_CDownloadOptions(this.downloadFormat, this.asUrl);
                    opts.asc_setAdvancedOptions(this.adjPrintParams);
                    opts.asc_setIsSaveAs(this.asUrl);
                    this.downloadWopiPath && opts.asc_setWopiSaveAsPath(this.downloadWopiPath);
                    this.api.asc_DownloadAs(opts);
                }
                Common.component.Analytics.trackEvent((this.printSettingsDlg.type=='print') ? 'Print' : 'DownloadAs');
                Common.component.Analytics.trackEvent('ToolBar', (this.printSettingsDlg.type=='print') ? 'Print' : 'DownloadAs');
                Common.NotificationCenter.trigger('edit:complete', view);
            } else {
                this.asUrl && Common.NotificationCenter.trigger('download:cancel');
                Common.NotificationCenter.trigger('edit:complete', view);
            }
            this.printSettingsDlg = null;
        },

        querySavePrintSettings: function(print, useSystemDialog) {
            var view = SSE.getController('Toolbar').getView('Toolbar');
            this.savePageOptions(this.printSettings, print === 'save');
            this._isPrint = print === 'print';
            this.printSettings.applySettings();

            var printType = this.printSettings.getRange();
            this.adjPrintParams.asc_setPrintType(printType);
            this.adjPrintParams.asc_setPageOptionsMap(this._changedProps);
            this.adjPrintParams.asc_setIgnorePrintArea(this.printSettings.getIgnorePrintArea());
            this.adjPrintParams.asc_setActiveSheetsArray(this.getActiveSheetsArray(this.printSettings));
            var pageFrom = this.printSettings.getPagesFrom(),
                pageTo = this.printSettings.getPagesTo();
            if (pageFrom > pageTo) {
                var t = pageFrom;
                pageFrom = pageTo;
                pageTo = t;
            }
            this.adjPrintParams.asc_setStartPageIndex(pageFrom > 0 ? pageFrom - 1 : null);
            this.adjPrintParams.asc_setEndPageIndex(pageTo > 0 ? pageTo - 1 : null);

            var sheetIndex = printType === Asc.c_oAscPrintType.EntireWorkbook ? 0 : this.api.asc_getActiveWorksheetIndex(),
                props = this._changedProps[sheetIndex] || this.api.asc_getPageOptions(sheetIndex),
                pageSetup = props.asc_getPageSetup(),
                size = [pageSetup.asc_getWidth(), pageSetup.asc_getHeight()],
                orientationOption = (this.printSettings.cmbPaperOrientation ? this.printSettings.cmbPaperOrientation.getSelectedRecord() : null),
                orientation = orientationOption && orientationOption.value === 'auto'
                    ? 'auto'
                    :  (!pageSetup.asc_getOrientation() ? 'portrait' : 'landscape'),
                printerOption = (this.printSettings.cmbPrinter ? this.printSettings.cmbPrinter.getSelectedRecord() : null),
                colorPrintingValue = this.printSettings.cmbColorPrinting
                    ? this.printSettings.cmbColorPrinting.getValue()
                    : null;
                    
            this.adjPrintParams.asc_setNativeOptions({
                usesystemdialog: useSystemDialog,
                printer: printerOption ? printerOption.value : null,
                colorMode: colorPrintingValue === 'color',
                paperSize: {
                    w: size[0],
                    h: size[1],
                    preset: this.findPagePreset(this.printSettings, size[0], size[1])
                },
                paperOrientation: orientation,
                copies: this.printSettings.spnCopies ? this.printSettings.spnCopies.getNumberValue() || 1 : 1,
                sides: this.printSettings.cmbSides ? this.printSettings.cmbSides.getValue() : 'one'
            });

            if (print === 'print') {
                var opts = new Asc.asc_CDownloadOptions(null, Common.Utils.isChrome || Common.Utils.isOpera || Common.Utils.isGecko && Common.Utils.firefoxVersion>86);
                opts.asc_setAdvancedOptions(this.adjPrintParams);
                this.api.asc_Print(opts);
                this._isPrint = false;
            } else if (print === 'print-pdf') {
                var opts = new Asc.asc_CDownloadOptions(Asc.c_oAscFileType.PDF);
                opts.asc_setAdvancedOptions(this.adjPrintParams);
                this.api.asc_DownloadAs(opts);
            }
            Common.NotificationCenter.trigger('edit:complete', view);
        },

        registerControlEvents: function(panel) {
            panel.cmbPaperSize.on('selected', _.bind(this.propertyChange, this, panel));
            panel.cmbPaperOrientation.on('selected', _.bind(this.propertyChange, this, panel, 'orientation'));
            panel.cmbLayout.on('selected', _.bind(this.propertyChange, this, panel, 'scale'));
            panel.cmbPaperMargins.on('selected', _.bind(this.propertyChange, this, panel, 'margins'));
            panel.chPrintGrid.on('change', _.bind(this.propertyChange, this, panel));
            panel.chPrintRows.on('change', _.bind(this.propertyChange, this, panel));
            panel.txtRangeTop.on('changed:after', _.bind(this.propertyChange, this, panel));
            panel.txtRangeLeft.on('changed:after', _.bind(this.propertyChange, this, panel));
            panel.txtRangeTop.on('button:click', _.bind(this.onPresetSelect, this, panel, 'top', panel.btnPresetsTop.menu, {value: 'select'}));
            panel.txtRangeLeft.on('button:click', _.bind(this.onPresetSelect, this, panel, 'left', panel.btnPresetsLeft.menu, {value: 'select'}));
            panel.btnPresetsTop.menu.on('item:click', _.bind(this.onPresetSelect, this, panel, 'top'));
            panel.btnPresetsLeft.menu.on('item:click', _.bind(this.onPresetSelect, this, panel, 'left'));
            if (panel.spnFirstPage) {
                panel.spnFirstPage.on('change', _.bind(this.propertyChange, this, panel, 'firstpage'));
            }
        },

        propertyChange: function(panel, property, combo, record) {
            var me = this;
            var setChanges = function () {
                if (me._changedProps) {
                    var currentSheet = panel.cmbSheet.getValue();
                    me._changedProps[currentSheet] = me.getPageOptions(panel, currentSheet, property === 'firstpage');
                    me._smartPending && delete me._smartPending[currentSheet];   // the user took over this sheet
                    me.updatePreview();
                }
            };
            if(property === 'orientation' && record.value != 'auto') {
                this._state.pgorient = record.value;
            }
            if (property === 'scale' && record.value === 'customoptions') {
                var props = (me._changedProps.length > 0 && me._changedProps[panel.cmbSheet.getValue()]) ? me._changedProps[panel.cmbSheet.getValue()] : me.api.asc_getPageOptions(panel.cmbSheet.getValue(), true);
                var win = new SSE.Views.ScaleDialog({
                    api: me.api,
                    props: props,
                    handler: function(dlg, result) {
                        if (dlg == 'ok') {
                            if (me.api && result) {
                                me.fitWidth = result.width;
                                me.fitHeight = result.height;
                                me.fitScale = result.scale;
                                me.setScaling(panel, me.fitWidth, me.fitHeight, me.fitScale);
                                setChanges();
                            }
                        } else {
                            var opt = props.asc_getPageSetup(),
                                fitwidth = opt.asc_getFitToWidth(),
                                fitheight = opt.asc_getFitToHeight(),
                                fitscale = opt.asc_getScale();
                            me.setScaling(panel, fitwidth, fitheight, fitscale);
                        }
                        Common.NotificationCenter.trigger('edit:complete');
                    }
                });
                win.show();
                Common.NotificationCenter.trigger('edit:complete', this.toolbar);
            } else if (property === 'margins' && record.value === -1) {
                var props = (me._changedProps.length > 0 && me._changedProps[panel.cmbSheet.getValue()]) ? me._changedProps[panel.cmbSheet.getValue()] : me.api.asc_getPageOptions(panel.cmbSheet.getValue(), true);
                var win = new SSE.Views.PageMarginsDialog({
                    api: me.api,
                    handler: function(dlg, result) {
                        var opt;
                        if (result == 'ok') {
                            opt = dlg.getSettings();
                            var margins = opt.margins;
                            Common.localStorage.setItem("sse-pgmargins-top", margins.asc_getTop());
                            Common.localStorage.setItem("sse-pgmargins-left", margins.asc_getLeft());
                            Common.localStorage.setItem("sse-pgmargins-bottom", margins.asc_getBottom());
                            Common.localStorage.setItem("sse-pgmargins-right", margins.asc_getRight());
                            Common.NotificationCenter.trigger('margins:update', margins, panel);
                            me.setMargins(panel, margins);
                            var currentSheet = panel.cmbSheet.getValue();
                            me._margins[currentSheet] = margins;
                            if (me._changedProps && me._changedProps[currentSheet]) {
                                me._changedProps[currentSheet].asc_setVerticalCentered(opt.vertical);
                                me._changedProps[currentSheet].asc_setHorizontalCentered(opt.horizontal);
                            }
                            setChanges();
                            Common.NotificationCenter.trigger('edit:complete');
                        } else {
                            me.setMargins(panel, props.asc_getPageMargins());
                        }
                    }
                }).on('close', function() {
                    panel.cmbPaperMargins.focus();
                });
                win.show();
                win.setSettings(props);
            } else {
                setChanges();
            }
        },

        getPrintParams: function() {
            return this.adjPrintParams;
        },

        setScaling: function (panel, width, height, scale) {
            var value;
            if (!width && !height && scale === 100) value = 0;
            else if (width === 1 && height === 1) value = 1;
            else if (width === 1 && !height) value = 2;
            else if (!width && height === 1) value = 3;
            else value = 4;
            panel.addCustomScale(value === 4);
            panel.cmbLayout.setValue(value, true);
        },

        setMargins: function (panel, props) {
            if (props) {
                var left = props.asc_getLeft(),
                    top = props.asc_getTop(),
                    right = props.asc_getRight(),
                    bottom = props.asc_getBottom(),
                    store = panel.cmbPaperMargins.store,
                    item = null;
                for (var i = 0; i < store.length - 1; i++) {
                    var rec = store.at(i),
                        size = rec.get('size');
                    if (typeof(size) == 'object' &&
                        Math.abs(size[0] - top) < 0.1 && Math.abs(size[1] - left) < 0.1 &&
                        Math.abs(size[2] - bottom) < 0.1 && Math.abs(size[3] - right) < 0.1) {
                        item = rec;
                    }
                }
                if (item)
                    panel.cmbPaperMargins.setValue(item.get('value'));
                else
                    panel.cmbPaperMargins.setValue(this.txtCustom);
            }
        },

        onUpdateLastCustomMargins: function(props, panel) {
            this._lastMargins = props;
            if (panel) {
                var top = props ? props.asc_getTop() : Common.localStorage.getItem("sse-pgmargins-top"),
                    left = props ? props.asc_getLeft() : Common.localStorage.getItem("sse-pgmargins-left"),
                    bottom = props ? props.asc_getBottom() : Common.localStorage.getItem("sse-pgmargins-bottom"),
                    right = props ? props.asc_getRight() : Common.localStorage.getItem("sse-pgmargins-right");
                if ( top !== null && left !== null && bottom !== null && right !== null ) {
                    var rec = panel.cmbPaperMargins.store.at(0);
                    if (rec.get('value') === -2)
                        rec.set('size', [parseFloat(top), parseFloat(left), parseFloat(bottom), parseFloat(right)]);
                    else
                        panel.cmbPaperMargins.store.unshift({ value: -2, displayValue: panel.txtMarginsLast, size: [parseFloat(top), parseFloat(left), parseFloat(bottom), parseFloat(right)]});
                    panel.cmbPaperMargins.onResetItems();
                }
            }
        },

        setPrintersInfo: function(currentPrinter, list, isWaitingForPrinters) {
            this._state.currentPrinter = currentPrinter || this._state.currentPrinter;
            this._state.printersList = _.uniq(_.union(this._state.printersList, list), function(option) {
                return option.name;
            });
            this._state.isWaitingForPrinters = !!isWaitingForPrinters;
            this._state.shouldUpdateCmbPrinter = true;

            if(this.printSettings && this.printSettings.isVisible() && this._state.shouldUpdateCmbPrinter) {
                this.updateCmbPrinter();
            }
        },

        updateCmbPrinter: function() {
            this.printSettings.updateCmbPrinter(this._state.currentPrinter, this._state.printersList, this._state.isWaitingForPrinters);
            this._state.shouldUpdateCmbPrinter = false;
        },

        fillComponents: function(panel, selectdata) {
            var me = this;
            panel.txtRangeTop.validation = function(value) {
                if (_.isEmpty(value)) {
                    return true;
                }
                var isvalid = me.api.asc_checkDataRange(Asc.c_oAscSelectionDialogType.PrintTitles, value, false);
                return (isvalid==Asc.c_oAscError.ID.DataRangeError) ? me.textInvalidRange : true;
            };
            selectdata && panel.txtRangeTop.updateBtnHint(this.textSelectRange);

            panel.txtRangeLeft.validation = function(value) {
                if (_.isEmpty(value)) {
                    return true;
                }
                var isvalid = me.api.asc_checkDataRange(Asc.c_oAscSelectionDialogType.PrintTitles, value, false);
                return (isvalid==Asc.c_oAscError.ID.DataRangeError) ? me.textInvalidRange : true;
            };
            selectdata && panel.txtRangeLeft.updateBtnHint(this.textSelectRange);

            var data = ((selectdata) ? [{caption: this.textSelectRange + '...', value: 'select'}] : []).concat([
                {caption: this.textFrozenRows, value: 'frozen'},
                {caption: this.textFirstRow, value: 'first'},
                {caption: '--'},
                {caption: this.textNoRepeat, value: 'empty'}
            ]);
            panel.btnPresetsTop.setMenu(new Common.UI.Menu({
                style: 'min-width: 100px;',
                maxHeight: 200,
                additionalAlign: panel.menuAddAlign,
                items: data
            }));
            data = ((selectdata) ? [{caption: this.textSelectRange + '...', value: 'select'}] : []).concat([
                {caption: this.textFrozenCols, value: 'frozen'},
                {caption: this.textFirstCol, value: 'first'},
                {caption: '--'},
                {caption: this.textNoRepeat, value: 'empty'}
            ]);
            panel.btnPresetsLeft.setMenu(new Common.UI.Menu({
                style: 'min-width: 100px;',
                maxHeight: 200,
                additionalAlign: panel.menuAddAlign,
                items: data
            }));
        },

        onPresetSelect: function(panel, type, menu, item) {
            var txtRange = (type=='top') ? panel.txtRangeTop : panel.txtRangeLeft;
            if (item.value == 'select') {
                var me = this;
                if (me.api) {
                    panel.btnPresetsTop.menu.options.additionalAlign = panel.menuAddAlign;
                    panel.btnPresetsLeft.menu.options.additionalAlign = panel.menuAddAlign;

                    var handlerDlg = function(dlg, result) {
                        if (result == 'ok') {
                            var valid = dlg.getSettings();
                            if (type=='top')
                                panel.dataRangeTop = valid;
                            else
                                panel.dataRangeLeft = valid;
                            txtRange.setValue(valid);
                            txtRange.checkValidate();
                            txtRange._input.blur();
                        }
                    };

                    var win = new SSE.Views.CellRangeDialog({
                        handler: handlerDlg
                    }).on('close', function() {
                        panel.show();
                        _.delay(function(){
                            txtRange.focus();
                        },1);
                    });

                    var xy = Common.Utils.getOffset(panel.$window);
                    panel.hide();
                    win.show(panel.$window, xy);
                    win.setSettings({
                        api     : me.api,
                        range   : (!_.isEmpty(txtRange.getValue()) && (txtRange.checkValidate()==true)) ? txtRange.getValue() : ((type=='top') ? panel.dataRangeTop : panel.dataRangeLeft),
                        type    : Asc.c_oAscSelectionDialogType.PrintTitles
                    });
                }
            } else {
                var value = '';
                if (item.value == 'frozen')
                    value = this.api.asc_getPrintTitlesRange(Asc.c_oAscPrintTitlesRangeType.frozen, type=='left', panel.cmbSheet.getValue());
                else if (item.value == 'first')
                    value = this.api.asc_getPrintTitlesRange(Asc.c_oAscPrintTitlesRangeType.first, type=='left', panel.cmbSheet.getValue());
                txtRange.setValue(value);
                txtRange.checkValidate();
                txtRange._input.blur();
                if (type=='top')
                    panel.dataRangeTop = value;
                else
                    panel.dataRangeLeft = value;
            }
        },

        onHidePrintMenu: function () {
            if (this._previewPrepareFrame) {
                cancelAnimationFrame(this._previewPrepareFrame);
                this._previewPrepareFrame = null;
            }
            if (this._previewPrepareTimer) {
                clearTimeout(this._previewPrepareTimer);
                this._previewPrepareTimer = null;
            }
            if (this._isPreviewVisible) {
                this.api.asc_closePrintPreview(this._isPrint);
                this._isPreviewVisible = false;
            }
            this._isPreviewPreparing = false;
            this._previewUpdatePending = false;
        },

        onChangePreviewPage: function (next) {
            var index = this._navigationPreview.currentPage;
            if (next) {
                index++;
                index = Math.min(index, this._navigationPreview.pageCount - 1);
            } else {
                index--;
                index = Math.max(index, 0);
            }

            this.api.asc_drawPrintPreview(index);
            this.updateNavigationButtons(index, this._navigationPreview.pageCount);
            this.updatePrintRenderContainerSize(true);
        },

        onClickZoomToPageButton: function(button) {
            this.isZoomedToPage = button.pressed;
            this.updatePreview();
        },

        updatePrintRenderContainerSize: function(rerender) {
            var $preview = $('#print-preview');

            if (!this.isZoomedToPage) {
                var pageSetup = this._changedProps[this.printSettings.cmbSheet.getValue()].asc_getPageSetup(),
                    orientation = pageSetup.asc_getOrientation(),
                    width = AscCommon.mm2pix(pageSetup.asc_getWidth()),
                    height = AscCommon.mm2pix(pageSetup.asc_getHeight());

                $preview.css({
                    width: 'max(100%, {}px)'.replace('{}', orientation===1 ? height : width),
                    height: 'max(100%, {}px)'.replace('{}', orientation===1 ? width : height)
                });
                this.printSettings.printScroller.update({ suppressScrollX: false, suppressScrollY: false });
            } else {
                $preview.css({ width: '', height: '' })
                this.printSettings.printScroller.update({ suppressScrollX: true, suppressScrollY: true });
            }

            $('#print-preview-wrapper').css('display', this.isZoomedToPage ? '' : 'flex');

            this.printSettings.printScroller.scrollTop(0);

            if (rerender) {
                this.api.asc_drawPrintPreview(this._navigationPreview.currentPage);
                this.printSettings.printScroller && this.printSettings.printScroller.update();
            }
        },

        onPreviewWheel: function (e) {
            if (e.ctrlKey) {
                e.preventDefault();
                e.stopImmediatePropagation();
            }
            this.printSettings.txtRangeTop.cmpEl.find('input:focus').blur();
            this.printSettings.txtRangeLeft.cmpEl.find('input:focus').blur();
            var forward = e.deltaY > 0;
            this.onChangePreviewPage(forward);
        },

        onKeypressPageNumber: function (input, e) {
            if (e.keyCode === Common.UI.Keys.RETURN) {
                var box = this.printSettings.$el.find('#print-number-page'),
                    edit = box.find('input[type=text]'), page = parseInt(edit.val());
                if (!page || page > this._navigationPreview.pageCount || page < 0) {
                    edit.select();
                    this.printSettings.txtNumberPage.setValue(this._navigationPreview.currentPage + 1);
                    this.printSettings.txtNumberPage.checkValidate();
                    return false;
                }

                box.focus(); // for IE

                var newPage = page - 1;
                this.api.asc_drawPrintPreview(newPage);
                this.updateNavigationButtons(newPage, this._navigationPreview.pageCount);
                this.updatePrintRenderContainerSize(true);

                return false;
            }
        },

        onKeyupPageNumber: function (input, e) {
            if (e.keyCode === Common.UI.Keys.ESC) {
                var box = this.printSettings.$el.find('#print-number-page');
                box.focus(); // for IE
                this.api.asc_enableKeyEvents(true);
                return false;
            }
        },

        onBlurPageNumber: function () {
            if (this.printSettings.txtNumberPage.getValue() != this._navigationPreview.currentPage + 1) {
                this.printSettings.txtNumberPage.setValue(this._navigationPreview.currentPage + 1);
                this.printSettings.txtNumberPage.checkValidate();
            }
        },

        // ---- print range: which sheets, empty states ---------------------------------------------------------------
        // The engine prints the sheets listed in the active sheets array (ActiveSheets); "Choose sheets" fills it from the list.
        getActiveSheetsArray: function (panel) {
            var printType = panel.getRange();
            if (panel.isChooseSheets && panel.isChooseSheets()) return this.getCheckedSheets();
            return printType === Asc.c_oAscPrintType.Selection || printType === Asc.c_oAscPrintType.ActiveSheets ? SSE.getController('Statusbar').getSelectTabs() : null;
        },

        getCheckedSheets: function () {
            var res = [], wc = this.api.asc_getWorksheetsCount();
            for (var i = 0; i < wc; i++) {
                if (!this.api.asc_isWorksheetHidden(i) && this._checkedSheets[i] !== false) res.push(i);
            }
            return res;
        },

        updateSheetsList: function (panel) {
            if (!panel || !panel.$sheetsRow) return;
            var me = this, choose = panel.isChooseSheets();
            panel.$sheetsRow.toggleClass('hidden', !choose);
            if (!choose) return;
            panel.$sheetsList.empty();
            var wc = this.api.asc_getWorksheetsCount();
            for (var i = 0; i < wc; i++) {
                if (this.api.asc_isWorksheetHidden(i)) continue;
                var $label = $('<label style="display:block;margin:2px 0"></label>'),
                    $box = $('<input type="checkbox">').prop('checked', this._checkedSheets[i] !== false).data('sheet', i);
                $label.append($box, ' ', $('<span></span>').text(this.api.asc_getWorksheetName(i)));
                panel.$sheetsList.append($label);
            }
            panel.$sheetsList.off('change.eo').on('change.eo', 'input', function () {
                me._checkedSheets[$(this).data('sheet')] = $(this).prop('checked');
                me.updatePreview(true);
            });
        },

        // a single empty cell (or nothing) is selected
        isSelectionEmpty: function () {
            try {
                var range = this.api.asc_getActiveRangeStr(Asc.referenceType.A);
                if (!range) return true;
                if (range.indexOf(':') >= 0) return false;
                var info = this.api.asc_getCellInfo();
                return !(info.asc_getText() || (info.asc_getFormula && info.asc_getFormula()));
            } catch (e) { return false; }
        },

        // Preview or a notice instead of a blank page; Print and Save as PDF are disabled while there is nothing to print.
        showPreviewState: function (pageCount) {
            var panel = this.printSettings, text = this.printSettings.txtEmptyTable, empty = !pageCount;
            if (panel.getRange() === Asc.c_oAscPrintType.Selection && !panel.isChooseSheets()) {
                if (this.isSelectionEmpty()) { empty = true; }
                if (empty) text = panel.txtEmptySelection;
            } else if (panel.isChooseSheets() && !this.getCheckedSheets().length) {
                empty = true; text = panel.txtNoSheetChosen;
            }
            panel.$previewBox.toggleClass('hidden', empty);
            panel.$previewEmpty.toggleClass('hidden', !empty).children('div').text(text);
            if (this.mode && this.mode.isElixirLocal) {
                panel.btnsPrint.concat(panel.btnsPrintPDF || []).forEach(function (btn) { btn.setDisabled(empty); });
            }
            return empty ? 0 : pageCount;
        },

        // ---- smart defaults ------------------------------------------------------------------------------------
        // A wide sheet at the default 100% is preselected as "fit all columns on one page" (sideways when it is wider than
        // tall, centred horizontally). The same options object feeds the preview and the PDF; the document is not changed.
        getRangeInfo: function (index) {
            if (!this.api || typeof this.api.asc_GetPrintRangeInfo !== 'function') return null;
            if (!this._rangeInfo) {
                var adjust = new Asc.asc_CAdjustPrint();
                adjust.asc_setPrintType(Asc.c_oAscPrintType.EntireWorkbook);
                adjust.asc_setIgnorePrintArea(!!this.printSettings.getIgnorePrintArea());
                try { this._rangeInfo = this.api.asc_GetPrintRangeInfo(adjust) || []; } catch (e) { this._rangeInfo = []; }
            }
            return _.findWhere(this._rangeInfo, {sheetIndex: index}) || null;
        },

        applySmartDefaults: function (index) {
            if (!this.mode || !this.mode.isElixirLocal) return;
            var props = this._changedProps[index], setup = props && props.asc_getPageSetup(), info = this.getRangeInfo(index);
            if (!setup || !info) return;
            var widthMm = typeof info.widthMm === 'number' ? info.widthMm : null, heightMm = typeof info.heightMm === 'number' ? info.heightMm : null;
            var hasPrintArea = info.hasPrintArea;
            if (hasPrintArea === undefined) {
                try { hasPrintArea = !!this.api.wbModel.getDefinesNames('Print_Area', this.api.wbModel.getWorksheet(index).getId()); } catch (e) { hasPrintArea = false; }
            }
            var margins = props.asc_getPageMargins(),
                decision = PrintDefaults.decide({
                    stored: {scale: setup.asc_getScale(), fitToWidth: setup.asc_getFitToWidth(), fitToHeight: setup.asc_getFitToHeight(),
                        orientation: setup.asc_getOrientation(), horizontalCentered: props.asc_getHorizontalCentered()},
                    pageWidth: setup.asc_getWidth(), pageHeight: setup.asc_getHeight(),
                    margins: info.usedMargins || (margins && {left: margins.asc_getLeft(), right: margins.asc_getRight(), top: margins.asc_getTop(), bottom: margins.asc_getBottom()}),
                    rangeWidth: widthMm, rangeHeight: heightMm,
                    hasPrintArea: !!hasPrintArea && !this.printSettings.getIgnorePrintArea()
                });
            if (!decision.fitToWidth && decision.orientation === undefined) return;
            this._storedProps[index] = this.api.asc_getPageOptions(index, true, true);
            var storedScale = setup.asc_getScale();
            if (decision.fitToWidth) {
                setup.asc_setFitToWidth(1);
                setup.asc_setFitToHeight(decision.fitToHeight ? 1 : 0);   // 1 x 1: one page per sheet
                setup.asc_setScale(100);
                decision.horizontalCentered && props.asc_setHorizontalCentered(true);
            }
            if (decision.orientation !== undefined) setup.asc_setOrientation(decision.orientation);
            this._smartPending[index] = {orientation: decision.orientation !== undefined};
            if (decision.tinyScale) this._smartPending[index].tinyScale = storedScale;
        },

        // ---- notices -------------------------------------------------------------------------------------------
        // Non-blocking notices from the engine: sheets that would print tiny (with a one-click Fit to width) and
        // page margins larger than the page. asc_GetPrintSetupWarnings is preferred; the scale-only API is the fallback.
        updateScaleWarning: function (adjPrintParams) {
            var panel = this.printSettings, me = this;
            if (!panel || !panel.pnlSettings) return;
            var raw = null;
            if (this.api && typeof this.api.asc_GetPrintSetupWarnings === 'function') {
                try { raw = this.api.asc_GetPrintSetupWarnings(adjPrintParams); } catch (e) { raw = null; }
            } else if (this.api && typeof this.api.asc_GetPrintScaleWarnings === 'function') {
                try { raw = this.api.asc_GetPrintScaleWarnings(adjPrintParams); } catch (e) { raw = null; }
            }
            var warnings = PrintDefaults.normalizeWarnings(raw);
            // information: a sheet stored at a tiny scale was fitted to the page width for this print run
            if (this._smartPending) {
                for (var key in this._smartPending) {
                    if (this._smartPending[key].tinyScale !== undefined && this._changedProps && this._changedProps[key])
                        warnings.push({kind: 'fitted', sheetIndex: +key, name: this.api.asc_getWorksheetName(+key), scale: this._smartPending[key].tinyScale});
                }
            }
            if (!this._scaleWarning) {
                if (!warnings.length) return;
                this._scaleWarning = $('<div class="print-scale-warning" role="status" style="margin:0 0 12px;font-size:12px;line-height:16px"></div>');
                panel.pnlSettings.prepend(this._scaleWarning);
            }
            this._scaleWarning.toggleClass('hidden', !warnings.length).empty();
            var templates = {scale: this.txtScaleWarning, margins: this.txtMarginsWarning, fitted: this.txtFittedInfo};
            warnings.forEach(function (warning) {
                var $row = $('<div style="margin:0 0 6px;padding:8px 12px;border:1px solid #c19c00;border-radius:4px;background:rgba(255,185,0,.15)"></div>');
                $row.append($('<span></span>').text(PrintDefaults.formatWarning(warning, templates)));
                if (warning.kind === 'scale') {
                    $row.append(' ', $('<a href="#" class="link" role="button"></a>').text(me.txtFitToWidth).on('click', function (e) {
                        e.preventDefault();
                        me.fitSheetToWidth(warning.sheetIndex);
                    }));
                }
                me._scaleWarning.append($row);
            });
        },

        fitSheetToWidth: function (sheet) {
            var panel = this.printSettings;
            if (!this._changedProps) return;
            var props = this._changedProps[sheet] || (this._changedProps[sheet] = this.api.asc_getPageOptions(sheet, true, true)),
                setup = props.asc_getPageSetup();
            setup.asc_setFitToWidth(1);
            setup.asc_setFitToHeight(0);
            setup.asc_setScale(100);
            this._smartPending && delete this._smartPending[sheet];
            if (panel.cmbSheet.getValue() === sheet) this.fillPageOptions(panel, props, sheet);
            this.updatePreview(true);
        },

        updatePreview: function (needUpdate) {
            if (this._isPreviewPreparing) {
                this._previewUpdatePending = true;
                return;
            }
            if (this._isPreviewVisible) {
                this.printSettings.$previewBox.removeClass('hidden');

                var adjPrintParams = new Asc.asc_CAdjustPrint(),
                    printType = this.printSettings.getRange();
                adjPrintParams.asc_setPrintType(printType);
                adjPrintParams.asc_setPageOptionsMap(this._changedProps);
                adjPrintParams.asc_setIgnorePrintArea(this.printSettings.getIgnorePrintArea());
                adjPrintParams.asc_setActiveSheetsArray(this.getActiveSheetsArray(this.printSettings));
                var pageFrom = this.printSettings.getPagesFrom(),
                    pageTo = this.printSettings.getPagesTo();
                if (pageFrom > pageTo) {
                    var t = pageFrom;
                    pageFrom = pageTo;
                    pageTo = t;
                }
                adjPrintParams.asc_setStartPageIndex(pageFrom > 0 ? pageFrom - 1 : null);
                adjPrintParams.asc_setEndPageIndex(pageTo > 0 ? pageTo - 1 : null);

                var opts = new Asc.asc_CDownloadOptions(null, Common.Utils.isChrome || Common.Utils.isOpera || Common.Utils.isGecko && Common.Utils.firefoxVersion>86);
                opts.asc_setAdvancedOptions(adjPrintParams);

                var pageCount = this.api.asc_updatePrintPreview(opts);
                this.updateScaleWarning(adjPrintParams);
                pageCount = this.showPreviewState(pageCount);

                var newPage;
                if (this._currentPrintType !== printType) {
                    newPage = 0;
                    this._currentPrintType = printType;
                } else if (this._navigationPreview.currentPage > pageCount - 1) {
                    newPage = Math.max(0, pageCount - 1);
                } else {
                    newPage = this._navigationPreview.currentPage;
                }

                this.notUpdateSheetSettings = !needUpdate;
                this.updatePrintRenderContainerSize();
                this.api.asc_drawPrintPreview(newPage);
                this.printSettings.printScroller && this.printSettings.printScroller.update();
                this.updateNavigationButtons(newPage, pageCount);
            }
        },

        onApiChangePreviewSheet: function (index) {
            var item = this.printSettings.cmbSheet.store.findWhere({value: index});
            item && this.printSettings.updateActiveSheet(item.get('displayValue'));

            if (this.notUpdateSheetSettings) {
                this.notUpdateSheetSettings = false;
            } else if (item) {
                this.printSettings.cmbSheet.setValue(item.get('value'));
                this.comboSheetsChange(this.printSettings, this.printSettings.cmbSheet, item.toJSON());
            }
        },

        updateNavigationButtons: function (page, count) {
            this._navigationPreview.currentPage = page;
            this.printSettings.updateCurrentPage(page);
            this._navigationPreview.pageCount = count;
            this.printSettings.updateCountOfPages(count);
            this.disableNavButtons();
        },

        disableNavButtons: function (force) {
            if (force) {
                this.printSettings.btnPrevPage.setDisabled(true);
                this.printSettings.btnNextPage.setDisabled(true);
                return;
            }
            var curPage = this._navigationPreview.currentPage,
                pageCount = this._navigationPreview.pageCount;
            this.printSettings.btnPrevPage.setDisabled(curPage < 1);
            this.printSettings.btnNextPage.setDisabled(curPage > pageCount - 2);
        },

        onOpenHeaderSettings: function () {
            var pageSetup = this._changedProps[this.printSettings.cmbSheet.getValue()].asc_getPageSetup();
            SSE.getController('Toolbar').onEditHeaderClick(pageSetup);
        },

        onApiChangePreviewPage: function (page) {
            if (this._navigationPreview.currentPage !== page) {
                this._navigationPreview.currentPage = page;
                this.updateNavigationButtons(page, this._navigationPreview.pageCount);
                this.disableNavButtons();
            }
        },

        onApiPreviewSheetDataChanged: function (needUpdate) {
            if (needUpdate) {
                this.updatePreview();
            } else {
                this.notUpdateSheetSettings = true;
                this.api.asc_drawPrintPreview(this._navigationPreview.currentPage);
                this.updateNavigationButtons(this._navigationPreview.currentPage, this._navigationPreview.pageCount);
                this.printSettings.printScroller && this.printSettings.printScroller.update();
            }
        },

        strAllSheets: 'All Sheets',
        txtCustom: 'Custom',
        textInvalidRange:   'ERROR! Invalid cells range',
        textRepeat: 'Repeat...',
        textNoRepeat: 'Not repeat',
        textSelectRange: 'Select range',
        textFrozenRows: 'Frozen rows',
        textFrozenCols: 'Frozen columns',
        textFirstRow: 'First row',
        textFirstCol: 'First column',
        txtZoomToPage: 'Zoom to page',
        txtScaleWarning: 'Sheet {name} is set to {scale}%: text will be tiny. Use Fit to width.',
        txtMarginsWarning: 'Sheet {name} has page margins larger than the page; default margins are used for printing.',
        txtFitToWidth: 'Fit to width',
        txtFittedInfo: 'Sheet {name} was stored at {scale}%: fitted to the page width for printing.',
    }, SSE.Controllers.Print || {}));
});
