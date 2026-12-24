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
/**
 *  ParagraphSettings.js
 *
 *  Created on 1/23/14
 *
 */

define([
    'text!documenteditor/main/app/template/ParagraphSettings.template',
    'jquery',
    'underscore',
    'backbone',
    'documenteditor/main/app/utils/LineSpacing',
    'documenteditor/main/app/utils/ParagraphCharacterUnits',
    'common/main/lib/component/ComboBox',
    'common/main/lib/component/MetricSpinner',
    'common/main/lib/component/CheckBox',
    'common/main/lib/component/ThemeColorPalette',
    'common/main/lib/component/ColorButton'
], function (menuTemplate, $, _, Backbone, LineSpacingUtils, ParagraphCharacterUnits) {
    'use strict';

    DE.Views.ParagraphSettings = Backbone.View.extend(_.extend({
        el: '#id-paragraph-settings',

        // Compile our stats template
        template: _.template(menuTemplate),

        // Delegated events for creating new items, and clearing completed ones.
        events: {
        },

        options: {
            alias: 'ParagraphSettings'
        },

        initialize: function () {
            this._initSettings = true;

            this._state = {
                LineRuleIdx: null,
                LineHeight: null,
                LineSpacingBefore: null,
                LineSpacingAfter: null,
                AddInterval: false,
                BackColor: '#000000',
                DisabledControls: true,
                HideTextOnlySettings: false,
                LeftIndent: null,
                RightIndent: null,
                FirstLine: null,
                CurSpecial: undefined
            };
            this.spinners = [];
            this.lockedControls = [];
            this._locked = true;
            this.isChart = false;
            this.isSmartArtInternal = false;

            this._arrLineRule = LineSpacingUtils.createItems({
                single: this.textSingle,
                oneHalf: this.textOneHalf,
                double: this.textDouble,
                atLeast: this.textAtLeast,
                exactly: this.textExact,
                multiple: this.textAuto
            }, c_paragraphLinerule);

            this._arrSpecial = [
                {displayValue: this.textNoneSpecial, value: c_paragraphSpecial.NONE_SPECIAL, defaultValue: 0},
                {displayValue: this.textFirstLine, value: c_paragraphSpecial.FIRST_LINE, defaultValue: 12.7},
                {displayValue: this.textHanging, value: c_paragraphSpecial.HANGING, defaultValue: 12.7}
            ];

            this.render();
        },

        render: function () {
            var $markup = $(this.template({
                scope: this
            }));

            var me = this;

            // Short Size
            this.cmbLineRule = new Common.UI.ComboBox({
                el: $markup.findById('#paragraph-combo-line-rule'),
                cls: 'input-group-nr',
                menuStyle: 'min-width: 85px;',
                editable: false,
                data: this._arrLineRule,
                disabled: this._locked,
                dataHint: '1',
                dataHintDirection: 'bottom',
                dataHintOffset: 'big',
                ariaLabel: this.strLineHeight
            });
            this.cmbLineRule.setValue('');
            this.lockedControls.push(this.cmbLineRule);

            this.numLineHeight = new Common.UI.MetricSpinner({
                el: $markup.findById('#paragraph-spin-line-height'),
                step: .01,
                width: 85,
                value: '',
                defaultUnit : "",
                maxValue: 132,
                minValue: 0.5,
                disabled: this._locked,
                dataHint: '1',
                dataHintDirection: 'bottom',
                dataHintOffset: 'big',
                ariaLabel: this.strLineHeight
            });
            this.lockedControls.push(this.numLineHeight);

            this.numSpacingBefore = new Common.UI.MetricSpinner({
                el: $markup.findById('#paragraph-spin-spacing-before'),
                step: .1,
                width: 85,
                value: '',
                defaultUnit : "cm",
                preserveTypedUnit : true,
                maxValue: 55.88,
                minValue: 0,
                allowAuto   : true,
                autoText    : this.txtAutoText,
                disabled: this._locked,
                dataHint: '1',
                dataHintDirection: 'bottom',
                dataHintOffset: 'big',
                ariaLabel: this.strParagraphSpacing + ' ' + this.strSpacingBefore
            });
            this.spinners.push(this.numSpacingBefore);
            this.lockedControls.push(this.numSpacingBefore);

            this.numSpacingAfter = new Common.UI.MetricSpinner({
                el: $markup.findById('#paragraph-spin-spacing-after'),
                step: .1,
                width: 85,
                value: '',
                defaultUnit : "cm",
                preserveTypedUnit : true,
                maxValue: 55.88,
                minValue: 0,
                allowAuto   : true,
                autoText    : this.txtAutoText,
                disabled: this._locked,
                dataHint: '1',
                dataHintDirection: 'bottom',
                dataHintOffset: 'big',
                ariaLabel: this.strParagraphSpacing + ' ' + this.strSpacingAfter
            });
            this.spinners.push(this.numSpacingAfter);
            this.lockedControls.push(this.numSpacingAfter);

            this.chAddInterval = new Common.UI.CheckBox({
                el: $markup.findById('#paragraph-checkbox-add-interval'),
                labelText: this.strSomeParagraphSpace,
                disabled: this._locked,
                dataHint: '1',
                dataHintDirection: 'left',
                dataHintOffset: 'small'
            });
            this.lockedControls.push(this.chAddInterval);

            this.btnColor = new Common.UI.ColorButton({
                parentEl: $markup.findById('#paragraph-color-btn'),
                disabled: this._locked,
                transparent: true,
                menu: true,
                eyeDropper: true,
                dataHint: '1',
                dataHintDirection: 'bottom',
                dataHintOffset: 'medium'
            });
            this.lockedControls.push(this.btnColor);

            this.numIndentsLeft = new Common.UI.MetricSpinner({
                el: $markup.findById('#paragraph-spin-indent-left'),
                step: .1,
                width: 85,
                defaultUnit : "cm",
                preserveTypedUnit : true,
                defaultValue : 0,
                value: '0 cm',
                maxValue: 55.87,
                minValue: -55.87,
                disabled: this._locked,
                dataHint: '1',
                dataHintDirection: 'bottom',
                dataHintOffset: 'big',
                ariaLabel: this.strIndent + ' ' + this.strIndentsLeftText
            });
            this.spinners.push(this.numIndentsLeft);
            this.lockedControls.push(this.numIndentsLeft);

            this.numIndentsRight = new Common.UI.MetricSpinner({
                el: $markup.findById('#paragraph-spin-indent-right'),
                step: .1,
                width: 85,
                defaultUnit : "cm",
                preserveTypedUnit : true,
                defaultValue : 0,
                value: '0 cm',
                maxValue: 55.87,
                minValue: -55.87,
                disabled: this._locked,
                dataHint: '1',
                dataHintDirection: 'bottom',
                dataHintOffset: 'big',
                ariaLabel: this.strIndent + ' ' + this.strIndentsRightText
            });
            this.spinners.push(this.numIndentsRight);
            this.lockedControls.push(this.numIndentsRight);

            this.lblIndentsLeft = $markup.findById('#paragraph-lbl-indent-left');
            this.lblIndentsRight = $markup.findById('#paragraph-lbl-indent-right');

            this.cmbSpecial = new Common.UI.ComboBox({
                el: $markup.findById('#paragraph-combo-special'),
                cls: 'input-group-nr',
                editable: false,
                data: this._arrSpecial,
                style: 'width: 85px;',
                menuStyle   : 'min-width: 85px;',
                disabled: this._locked,
                dataHint: '1',
                dataHintDirection: 'bottom',
                dataHintOffset: 'big',
                ariaLabel: this.strIndent + ' ' + this.strIndentsSpecial
            });
            this.cmbSpecial.setValue('');
            this.lockedControls.push(this.cmbSpecial);

            this.numSpecialBy = new Common.UI.MetricSpinner({
                el: $markup.findById('#paragraph-spin-special-by'),
                step: .1,
                width: 85,
                defaultUnit : "cm",
                preserveTypedUnit : true,
                defaultValue : 0,
                value: '0 cm',
                maxValue: 55.87,
                minValue: 0,
                disabled: this._locked,
                dataHint: '1',
                dataHintDirection: 'bottom',
                dataHintOffset: 'big',
                ariaLabel: this.strIndent + ' ' + this.strIndentsSpecial
            });
            this.spinners.push(this.numSpecialBy);
            this.lockedControls.push(this.numSpecialBy);

            this.numLineHeight.on('change', this.onNumLineHeightChange.bind(this));
            this.numSpacingBefore.on('change', this.onNumSpacingBeforeChange.bind(this));
            this.numSpacingAfter.on('change', this.onNumSpacingAfterChange.bind(this));
            this.numLineHeight.on('inputleave', function(){ me.fireEvent('editcomplete', me);});
            this.numSpacingBefore.on('inputleave', function(){ me.fireEvent('editcomplete', me);});
            this.numSpacingAfter.on('inputleave', function(){ me.fireEvent('editcomplete', me);});
            this.chAddInterval.on('change', this.onAddIntervalChange.bind(this));
            this.cmbLineRule.on('selected', this.onLineRuleSelect.bind(this));
            this.cmbLineRule.on('hide:after', this.onHideMenus.bind(this));
            this.btnColor.on('color:select', this.onColorPickerSelect.bind(this));
            this.btnColor.on('eyedropper:start', this.onEyedropperStart.bind(this));
            this.btnColor.on('eyedropper:end', this.onEyedropperEnd.bind(this));
            this.numIndentsLeft.on('change', this.onNumIndentsLeftChange.bind(this));
            this.numIndentsRight.on('change', this.onNumIndentsRightChange.bind(this));
            this.numSpecialBy.on('change', this.onFirstLineChange.bind(this));
            this.cmbSpecial.on('selected', _.bind(this.onSpecialSelect, this));
            this.numIndentsLeft.on('inputleave', function(){ me.fireEvent('editcomplete', me);});
            this.numIndentsRight.on('inputleave', function(){ me.fireEvent('editcomplete', me);});
            this.numSpecialBy.on('inputleave', function(){ me.fireEvent('editcomplete', me);});

            this.linkAdvanced = $markup.findById('#paragraph-advanced-link');
            this.linkAdvanced.toggleClass('disabled', this._locked);

            this.$el.on('click', '#paragraph-advanced-link', this.openAdvancedSettings.bind(this));
            this.$el.html($markup);

            this.TextOnlySettings = $('.text-only', this.$el);

            this.rendered = true;
        },

        setApi: function(api) {
            this.api = api;
            if (this.api) {
                this.api.asc_registerCallback('asc_onParaSpacingLine', _.bind(this._onLineSpacing, this));
            }
            return this;
        },

        onNumLineHeightChange: function(field, newValue, oldValue, eOpts){
            if ( this.cmbLineRule.getRawValue() === '' )
                return;
            var selectedId = this.cmbLineRule.getValue();
            var value = field.getNumberValue();
            var selectedItem = LineSpacingUtils.getItem(this._arrLineRule, selectedId);
            if (selectedItem && selectedItem.lineRule === c_paragraphLinerule.LINERULE_AUTO) {
                if (!LineSpacingUtils.isPresetLine(selectedId, value)) {
                    var multiple = LineSpacingUtils.getItem(this._arrLineRule, LineSpacingUtils.MULTIPLE);
                    this.cmbLineRule.setValue(multiple.value);
                    this._state.LineRuleIdx = multiple.value;
                    selectedId = multiple.value;
                }
                if (this.api)
                    this.api.put_PrLineSpacing(c_paragraphLinerule.LINERULE_AUTO, value);
            } else if (this.api) {
                this.api.put_PrLineSpacing(selectedItem.lineRule, Common.Utils.Metric.fnRecalcToMM(value));
            }
        },

        onNumSpacingBeforeChange: function(field, newValue, oldValue, eOpts){
            if (this.api)  {
                this._putSpacingValue(0, field);
            }
        },

        onNumSpacingAfterChange: function(field, newValue, oldValue, eOpts){
            if (this.api){
                this._putSpacingValue(1, field);
            }
        },

        onAddIntervalChange: function(field, newValue, oldValue, eOpts){
            if (this.api)
                this.api.put_AddSpaceBetweenPrg((field.getValue()=='checked'));
            this.fireEvent('editcomplete', this);
        },

        onLineRuleSelect: function(combo, record) {
            if (this.api)
                this.api.put_PrLineSpacing(record.lineRule, record.line);
            this.numLineHeight.setDefaultUnit(record.defaultUnit);
            this.numLineHeight.setMinValue(record.minValue);
            this.numLineHeight.setStep(record.step);
            this._state.LineRuleIdx = record.value;
            this.fireEvent('editcomplete', this);
        },

        _onLineSpacing: function(value) {
            var linerule = value.get_LineRule();
            var line = value.get_Line();

            var lineSpacingId = LineSpacingUtils.getId(linerule, line, c_paragraphLinerule);

            if ( this._state.LineRuleIdx!==lineSpacingId ) {
                this.cmbLineRule.setValue((lineSpacingId !== null) ? lineSpacingId : '');
                var rec = LineSpacingUtils.getItem(this._arrLineRule, (lineSpacingId !== null) ? lineSpacingId : LineSpacingUtils.MULTIPLE);
                this.numLineHeight.setMinValue(rec.minValue);
                this.numLineHeight.setDefaultUnit(rec.defaultUnit);
                this.numLineHeight.setStep(rec.step);

                this._state.LineRuleIdx=lineSpacingId;
            }

            if ( Math.abs(this._state.LineHeight-line)>0.001 ||
                (this._state.LineHeight===null || line===null)&&(this._state.LineHeight!==line)) {
                var val = '';
                if ( linerule == c_paragraphLinerule.LINERULE_AUTO ) {
                    val = line;
                } else if (linerule !== null && line !== null ) {
                    val = Common.Utils.Metric.fnRecalcFromMM(line);
                }
                this.numLineHeight.setValue((val !== null) ? val : '', true);

                this._state.LineHeight=line;
            }
        },

        onColorPickerSelect: function(btn, color) {
            this.BackColor = color;
            this._state.BackColor = this.BackColor;

            if (this.api) {
                if (color == 'transparent') {
                    this.api.put_ParagraphShade(false);
                } else {
                    this.api.put_ParagraphShade(true, Common.Utils.ThemeColor.getRgbColor(color));
                }
            }

            this.fireEvent('editcomplete', this);
        },

        onSpecialSelect: function(combo, record) {
            var special = record.value,
                specialBy = (special === c_paragraphSpecial.NONE_SPECIAL) ? 0 : this.numSpecialBy.getNumberValue();
            if (specialBy === 0 && special !== c_paragraphSpecial.NONE_SPECIAL)
                specialBy = this._useCharacterUnits ? 1 : Common.Utils.Metric.fnRecalcFromMM(this._arrSpecial[special].defaultValue);

            var props = new Asc.asc_CParagraphProperty();
            props.put_Ind(new Asc.asc_CParagraphInd());
            this._putFirstLineValue(props.get_Ind(), special, specialBy);
            var specialByMM = this._useCharacterUnits ? 0 : this.numSpecialBy.getNumberValueInMM();
            if (special === c_paragraphSpecial.HANGING && !this._useCharacterUnits)
                specialByMM = -specialByMM;
            if (specialByMM<0 || this._state.FirstLine<0) {
                var left = this._state.LeftIndent;
                if (!this._useCharacterUnits && left !== undefined && left !== null) {
                    props.get_Ind().put_Left(specialByMM<0 ? left-specialByMM : left);
                }
            }

            if (this.api)
                this.api.paraApply(props);
            this.fireEvent('editcomplete', this);
        },

        onFirstLineChange: function(field, newValue, oldValue, eOpts){
            var specialBy = field.getNumberValue();

            var props = new Asc.asc_CParagraphProperty();
            props.put_Ind(new Asc.asc_CParagraphInd());
            this._putFirstLineValue(props.get_Ind(), this._state.CurSpecial, specialBy);
            var specialByMM = this._useCharacterUnits ? 0 : field.getNumberValueInMM();
            if (this._state.CurSpecial === c_paragraphSpecial.HANGING && !this._useCharacterUnits)
                specialByMM = -specialByMM;
            if (specialByMM<0 || this._state.FirstLine<0) {
                var left = this._state.LeftIndent;
                if (!this._useCharacterUnits && left !== undefined && left !== null) {
                    props.get_Ind().put_Left(specialByMM<0 ? left-specialByMM : left);
                }
            }

            if (this.api)
                this.api.paraApply(props);
        },

        onNumIndentsLeftChange: function(field, newValue, oldValue, eOpts){
            var left = field.getNumberValueInMM();
            if (!this._useCharacterUnits && this._state.FirstLine<0) {
                left = left-this._state.FirstLine;
            }
            var props = new Asc.asc_CParagraphProperty();
            props.put_Ind(new Asc.asc_CParagraphInd());
            this._putIndentValue(props.get_Ind(), 'Left', field, left);
            if (this.api)
                this.api.paraApply(props);
        },

        onNumIndentsRightChange: function(field, newValue, oldValue, eOpts){
            var props = new Asc.asc_CParagraphProperty();
            props.put_Ind(new Asc.asc_CParagraphInd());
            this._putIndentValue(props.get_Ind(), 'Right', field, field.getNumberValueInMM());
            if (this.api)
                this.api.paraApply(props);
        },

        _putIndentValue: function(ind, side, field, length) {
            if (this._useCharacterUnits && field.getUnitValue() === this.textCharacterUnit) {
                ind['put_' + side + 'Chars'](Math.round(field.getNumberValue() * 100));
                ind['put_' + side](undefined);
            } else {
                ind['put_' + side](length);
                ind['put_' + side + 'Chars'](undefined);
            }
        },

        _putSpacingValue: function(side, field) {
            var props = new Asc.asc_CParagraphProperty();
            props.put_Spacing(new Asc.asc_CParagraphSpacing());
            var spacing = props.get_Spacing();
            if (this._useCharacterUnits && field.getUnitValue() === this.textLineUnit) {
                spacing['put_' + (side === 0 ? 'Before' : 'After') + 'Lines'](Math.round(field.getNumberValue() * 100));
                spacing['put_' + (side === 0 ? 'Before' : 'After')](undefined);
            } else {
                var value = field.getNumberValue();
                value = (value < 0) ? -1 : field.getNumberValueInMM();
                spacing['put_' + (side === 0 ? 'Before' : 'After')](value);
                spacing['put_' + (side === 0 ? 'Before' : 'After') + 'Lines'](undefined);
            }
            this.api.paraApply(props);
        },

        _putFirstLineValue: function(ind, special, value) {
            if (this._useCharacterUnits && this.numSpecialBy.getUnitValue() === this.textCharacterUnit) {
                var chars = Math.round(value * 100);
                ind.put_FirstLine(undefined);
                if (special === c_paragraphSpecial.HANGING) {
                    ind.put_HangingChars(chars);
                    ind.put_FirstLineChars(undefined);
                } else {
                    ind.put_FirstLineChars(chars);
                    ind.put_HangingChars(undefined);
                }
            } else {
                value = this.numSpecialBy.getNumberValueInMM();
                if (special === c_paragraphSpecial.HANGING)
                    value = -value;
                ind.put_FirstLine(value);
                ind.put_FirstLineChars(undefined);
                ind.put_HangingChars(undefined);
            }
        },

        _applyCharacterUnits: function(prop) {
            this._useCharacterUnits = ParagraphCharacterUnits.isEastAsianLocale(Common.Locale.getCurrentLanguage());
            this._charUnitSize = (prop.get_Ind() && prop.get_Ind().get_CharUnit()) || 0;
            this._lineUnitSize = (prop.get_Spacing() && prop.get_Spacing().get_LineUnit()) || 0;

            if (!this._useCharacterUnits || !this._charUnitSize || !this._lineUnitSize)
                return;

            this.numIndentsLeft.setCustomUnit(this.textCharacterUnit, this._charUnitSize, -1000, 1000);
            this.numIndentsRight.setCustomUnit(this.textCharacterUnit, this._charUnitSize, -1000, 1000);
            this.numSpecialBy.setCustomUnit(this.textCharacterUnit, this._charUnitSize, 0, 1000);
            this.numSpacingBefore.setCustomUnit(this.textLineUnit, this._lineUnitSize, 0, 1000);
            this.numSpacingAfter.setCustomUnit(this.textLineUnit, this._lineUnitSize, 0, 1000);

            this.numIndentsLeft.setStep(0.5);
            this.numIndentsRight.setStep(0.5);
            this.numSpecialBy.setStep(0.5);
            this.numSpacingBefore.setStep(0.5);
            this.numSpacingAfter.setStep(0.5);
        },

        _getIndentDisplayValue: function(ind, side, length) {
            if (!this._useCharacterUnits || !this._charUnitSize)
                return (length !== null && length !== undefined) ? Common.Utils.Metric.fnRecalcFromMM(length) : '';

            var chars = ind ? ind['get_' + side + 'Chars']() : null;
            if (chars !== null && chars !== undefined)
                return ParagraphCharacterUnits.fromMM(chars / 100 * this._charUnitSize, this._charUnitSize);
            return (length !== null && length !== undefined) ? ParagraphCharacterUnits.fromMM(length, this._charUnitSize) : '';
        },

        _getSpacingDisplayValue: function(spacing, side) {
            var value = spacing ? spacing['get_' + side]() : null;
            if (!this._useCharacterUnits || !this._lineUnitSize)
                return (value !== null && value !== undefined) ? (value < 0 ? value : Common.Utils.Metric.fnRecalcFromMM(value)) : '';

            var lines = spacing ? spacing['get_' + side + 'Lines']() : null;
            if (lines !== null && lines !== undefined)
                return ParagraphCharacterUnits.fromMM(lines / 100 * this._lineUnitSize, this._lineUnitSize);
            return (value !== null && value !== undefined) ? ParagraphCharacterUnits.fromMM(value, this._lineUnitSize) : '';
        },

        _getFirstLineDisplayValue: function(ind, length) {
            if (!this._useCharacterUnits || !this._charUnitSize)
                return (length !== null && length !== undefined) ? Math.abs(Common.Utils.Metric.fnRecalcFromMM(length)) : '';

            var firstChars = ind ? ind.get_FirstLineChars() : null;
            var hangingChars = ind ? ind.get_HangingChars() : null;
            if (firstChars !== null && firstChars !== undefined)
                return ParagraphCharacterUnits.fromMM(firstChars / 100 * this._charUnitSize, this._charUnitSize);
            if (hangingChars !== null && hangingChars !== undefined)
                return ParagraphCharacterUnits.fromMM(hangingChars / 100 * this._charUnitSize, this._charUnitSize);
            return (length !== null && length !== undefined) ? ParagraphCharacterUnits.fromMM(Math.abs(length), this._charUnitSize) : '';
        },

        _getSpecialValue: function(ind, first) {
            if (ind && ind.get_FirstLineChars() > 0)
                return c_paragraphSpecial.FIRST_LINE;
            if (ind && ind.get_HangingChars() > 0)
                return c_paragraphSpecial.HANGING;
            if (!ind)
                return c_paragraphSpecial.NONE_SPECIAL;
            if (!this._useCharacterUnits || !this._charUnitSize)
                return (first === 0) ? c_paragraphSpecial.NONE_SPECIAL : ((first > 0) ? c_paragraphSpecial.FIRST_LINE : c_paragraphSpecial.HANGING);
            return (first === 0 || first === null || first === undefined) ? c_paragraphSpecial.NONE_SPECIAL : ((first > 0) ? c_paragraphSpecial.FIRST_LINE : c_paragraphSpecial.HANGING);
        },

        ChangeSettings: function(prop) {
            if (this._initSettings)
                this.createDelayedElements();

            this.disableControls(this._locked);
            this.hideTextOnlySettings(this.isChart || this.isSmartArtInternal);

            if (prop) {
                this._applyCharacterUnits(prop);
                var Spacing = {
                    Line: prop.get_Spacing().get_Line(),
                    Before: prop.get_Spacing().get_Before(),
                    After: prop.get_Spacing().get_After(),
                    LineRule: prop.get_Spacing().get_LineRule()
                };

                var other = {
                    ContextualSpacing: prop.get_ContextualSpacing()
                };

                var lineSpacingId = LineSpacingUtils.getId(Spacing.LineRule, Spacing.Line, c_paragraphLinerule);

                if ( this._state.LineRuleIdx!==lineSpacingId ) {
                    this.cmbLineRule.setValue((lineSpacingId !== null) ? lineSpacingId : '');
                    var rec = LineSpacingUtils.getItem(this._arrLineRule, (lineSpacingId !== null) ? lineSpacingId : LineSpacingUtils.MULTIPLE);
                    this.numLineHeight.setMinValue(rec.minValue);
                    this.numLineHeight.setDefaultUnit(rec.defaultUnit);
                    this.numLineHeight.setStep(rec.step);

                    this._state.LineRuleIdx=lineSpacingId;
                }

                if ( Math.abs(this._state.LineHeight-Spacing.Line)>0.001 ||
                    (this._state.LineHeight===null || Spacing.Line===null)&&(this._state.LineHeight!==Spacing.Line)) {
                    var val = '';
                    if ( Spacing.LineRule == c_paragraphLinerule.LINERULE_AUTO ) {
                        val = Spacing.Line;
                    } else if (Spacing.LineRule !== null && Spacing.Line !== null ) {
                        val = Common.Utils.Metric.fnRecalcFromMM(Spacing.Line);
                    }
                    this.numLineHeight.setValue((val !== null) ?  val : '', true);

                    this._state.LineHeight=Spacing.Line;
                }

                if ( Math.abs(this._state.LineSpacingBefore-Spacing.Before)>0.001 ||
                    (this._state.LineSpacingBefore===null || Spacing.Before===null)&&(this._state.LineSpacingBefore!==Spacing.Before)) {

                    this.numSpacingBefore.setValue(this._getSpacingDisplayValue(prop.get_Spacing(), 'Before'), true);
                    this._state.LineSpacingBefore=Spacing.Before;
                }

                if ( Math.abs(this._state.LineSpacingAfter-Spacing.After)>0.001 ||
                    (this._state.LineSpacingAfter===null || Spacing.After===null)&&(this._state.LineSpacingAfter!==Spacing.After)) {

                    this.numSpacingAfter.setValue(this._getSpacingDisplayValue(prop.get_Spacing(), 'After'), true);
                    this._state.LineSpacingAfter=Spacing.After;
                }

                if ( this._state.AddInterval!==other.ContextualSpacing ) {
                    this.chAddInterval.setValue((other.ContextualSpacing !== null && other.ContextualSpacing !== undefined) ? other.ContextualSpacing : 'indeterminate', true);
                    this._state.AddInterval=other.ContextualSpacing;
                }

                var indents = prop.get_Ind(),
                    first = (indents !== null) ? indents.get_FirstLine() : null,
                    left = (indents !== null) ? indents.get_Left() : null;
                if (first<0 && left !== null)
                    left = left + first;
                if ( Math.abs(this._state.LeftIndent-left)>0.001 ||
                    (this._state.LeftIndent===null || left===null)&&(this._state.LeftIndent!==left)) {
                    this.numIndentsLeft.setValue(this._getIndentDisplayValue(indents, 'Left', left), true);
                    this._state.LeftIndent=left;
                }

                if ( Math.abs(this._state.FirstLine-first)>0.001 ||
                    (this._state.FirstLine===null || first===null)&&(this._state.FirstLine!==first)) {
                    this.numSpecialBy.setValue(this._getFirstLineDisplayValue(indents, first), true);
                    this._state.FirstLine=first;
                }

                var value = (indents !== null) ? indents.get_Right() : null;
                if ( Math.abs(this._state.RightIndent-value)>0.001 ||
                    (this._state.RightIndent===null || value===null)&&(this._state.RightIndent!==value)) {
                    this.numIndentsRight.setValue(this._getIndentDisplayValue(indents, 'Right', value), true);
                    this._state.RightIndent=value;
                }

                value = prop.asc_getRtlDirection();
                if (this._state.rtlDir !== value) {
                    this.lblIndentsLeft.text(value ? this.strSpacingBefore : this.strIndentsLeftText);
                    this.lblIndentsRight.text(value ? this.strSpacingAfter : this.strIndentsRightText);
                    this._state.rtlDir = value;
                }

                value = this._getSpecialValue(indents, first);
                if ( this._state.CurSpecial!==value ) {
                    this.cmbSpecial.setValue(value);
                    this._state.CurSpecial=value;
                }

                var shd = prop.get_Shade();
                if (shd!==null && shd!==undefined && shd.get_Value()===Asc.c_oAscShdClear) {
                    var color = shd.get_Color();
                    if (color) {
                        if (color.get_type() == Asc.c_oAscColor.COLOR_TYPE_SCHEME) {
                            this.BackColor = {color: Common.Utils.ThemeColor.getHexColor(color.get_r(), color.get_g(), color.get_b()), effectValue: color.get_value() };
                        } else {
                            this.BackColor = Common.Utils.ThemeColor.getHexColor(color.get_r(), color.get_g(), color.get_b());
                        }
                    } else
                        this.BackColor = 'transparent';
                } else {
                    this.BackColor = 'transparent';
                }

                var type1 = typeof(this.BackColor),
                    type2 = typeof(this._state.BackColor);
                if ( (type1 !== type2) || (type1=='object' &&
                    (this.BackColor.effectValue!==this._state.BackColor.effectValue || this._state.BackColor.color.indexOf(this.BackColor.color)<0)) ||
                    (type1!='object' && this._state.BackColor.indexOf(this.BackColor)<0 )) {

                    this.btnColor.setColor(this.BackColor);
                    Common.Utils.ThemeColor.selectPickerColorByEffect(this.BackColor, this.mnuColorPicker);
                    this._state.BackColor = this.BackColor;
                }
            }
        },

        updateMetricUnit: function() {
            if (this.spinners) {
                for (var i=0; i<this.spinners.length; i++) {
                    var spinner = this.spinners[i];
                    if (this._useCharacterUnits && (spinner.el.id == 'paragraph-spin-indent-left' || spinner.el.id == 'paragraph-spin-indent-right' || spinner.el.id == 'paragraph-spin-special-by' || spinner.el.id == 'paragraph-spin-spacing-before' || spinner.el.id == 'paragraph-spin-spacing-after'))
                        continue;
                    spinner.setDefaultUnit(Common.Utils.Metric.getCurrentMetricName());
                    if (spinner.el.id == 'paragraphadv-spin-position' || spinner.el.id == 'paragraph-spin-spacing-before' || spinner.el.id == 'paragraph-spin-spacing-after')
                        spinner.setStep(Common.Utils.Metric.getCurrentMetric()==Common.Utils.Metric.c_MetricUnits.pt ? 1 : 0.01);
                    else
                        spinner.setStep(Common.Utils.Metric.getCurrentMetric()==Common.Utils.Metric.c_MetricUnits.pt ? 1 : 0.1);
                }
            }
            var metricMinValue = parseFloat(Common.Utils.Metric.fnRecalcFromMM(0.3).toFixed(2));
            var metricStep = (Common.Utils.Metric.getCurrentMetric()==Common.Utils.Metric.c_MetricUnits.pt) ? 1 : 0.01;
            LineSpacingUtils.applyMetric(this._arrLineRule, Common.Utils.Metric.getCurrentMetricName(), metricMinValue, metricStep);
            if (this._state.LineRuleIdx !== null) {
                var rec = LineSpacingUtils.getItem(this._arrLineRule, this._state.LineRuleIdx);
                if (!rec) rec = LineSpacingUtils.getItem(this._arrLineRule, LineSpacingUtils.MULTIPLE);
                this.numLineHeight.setDefaultUnit(rec.defaultUnit);
                this.numLineHeight.setStep(rec.step);
                var val = '';
                if ( rec.lineRule === c_paragraphLinerule.LINERULE_AUTO ) {
                    val = this._state.LineHeight;
                } else if (this._state.LineHeight !== null ) {
                    val = Common.Utils.Metric.fnRecalcFromMM(this._state.LineHeight);
                }
                this.numLineHeight && this.numLineHeight.setValue((val !== null) ?  val : '', true);
            }

            var val = this._state.LineSpacingBefore;
            this.numSpacingBefore && this.numSpacingBefore.setValue((val !== null) ? ((val<0) ? val : Common.Utils.Metric.fnRecalcFromMM(val) ) : '', true);
            val = this._state.LineSpacingAfter;
            this.numSpacingAfter && this.numSpacingAfter.setValue((val !== null) ? ((val<0) ? val : Common.Utils.Metric.fnRecalcFromMM(val) ) : '', true);
        },

        createDelayedElements: function() {
            this._initSettings = false;
            this.UpdateThemeColors();
            this.updateMetricUnit();
        },

        openAdvancedSettings: function(e) {
            if (this.linkAdvanced.hasClass('disabled')) return;

            var me = this;
            var win;
            if (me.api && !this._locked){
                var selectedElements = me.api.getSelectedElements();
                if (selectedElements && selectedElements.length>0){
                    var elType, elValue;
                    for (var i = selectedElements.length - 1; i >= 0; i--) {
                        elType = selectedElements[i].get_ObjectType();
                        elValue = selectedElements[i].get_ObjectValue();
                        if (Asc.c_oAscTypeSelectElement.Paragraph == elType) {
                            if ( Common.Utils.checkComponentLoaded(DE.Views.ParagraphSettingsAdvanced) )
                                (new DE.Views.ParagraphSettingsAdvanced({
                                    tableStylerRows: 2,
                                    tableStylerColumns: 1,
                                    paragraphProps: elValue,
                                    borderProps: me.borderAdvancedProps,
                                    isChart: me.isChart,
                                    isSmartArtInternal: me.isSmartArtInternal,
                                    api: me.api,
                                    handler: function(result, value) {
                                        if (result == 'ok') {
                                            if (me.api) {
                                                me.borderAdvancedProps = value.borderProps;
                                                me.api.paraApply(value.paragraphProps);
                                            }
                                        }
                                        me.fireEvent('editcomplete', me);
                                    }
                                })).show();

                            break;
                        }
                    }
                }
            }
        },

        UpdateThemeColors: function() {
            if (!this.mnuColorPicker) {
                this.btnColor.setMenu();
                this.mnuColorPicker = this.btnColor.getPicker();
            }
            this.mnuColorPicker.updateColors(Common.Utils.ThemeColor.getEffectColors(), Common.Utils.ThemeColor.getStandartColors());
        },

        onHideMenus: function(menu, e, isFromInputControl){
            if (!isFromInputControl) this.fireEvent('editcomplete', this);
        },

        setLocked: function (locked) {
            this._locked = locked;
        },

        disableControls: function(disable) {
            if (this._state.DisabledControls!==disable) {
                this._state.DisabledControls = disable;
                _.each(this.lockedControls, function(item) {
                    item.setDisabled(disable);
                });
                this.linkAdvanced.toggleClass('disabled', disable);
            }
        },

        hideTextOnlySettings: function(value) {
            if (this._state.HideTextOnlySettings !== value) {
                this._state.HideTextOnlySettings = value;
                this.TextOnlySettings.toggleClass('hidden', value==true);
            }
        },

        onEyedropperStart: function (btn) {
            this.api.asc_startEyedropper(_.bind(btn.eyedropperEnd, btn));
            this.fireEvent('eyedropper', true);
        },

        onEyedropperEnd: function () {
            this.fireEvent('eyedropper', false);
        },

        strParagraphSpacing:    'Paragraph Spacing',
        textCharacterUnit: 'ch',
        textLineUnit: 'li',
        strSomeParagraphSpace:  'Don\'t add interval between paragraphs of the same style',
        strLineHeight:          'Line Spacing',
        strSpacingBefore:       'Before',
        strSpacingAfter:        'After',
        textAuto:               'Multiple',
        textAtLeast:            'At least',
        textExact:              'Exactly',
        textSingle:             'Single',
        textOneHalf:            '1.5 lines',
        textDouble:             'Double',
        textAdvanced:           'Show advanced settings',
        textAt:                 'At',
        txtAutoText:            'Auto',
        textBackColor:          'Background color',
        strIndent: 'Indents',
        strIndentsLeftText:     'Left',
        strIndentsRightText:    'Right',
        strIndentsSpecial: 'Special',
        textNoneSpecial: '(none)',
        textFirstLine: 'First line',
        textHanging: 'Hanging'
    }, DE.Views.ParagraphSettings || {}));
});
