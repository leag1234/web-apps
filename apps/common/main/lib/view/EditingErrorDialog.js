if (Common === undefined)
    var Common = {};

define(['common/main/lib/util/ProblemReport', 'common/main/lib/component/Window'], function (ProblemReport) {
    'use strict';

    Common.Views.EditingErrorDialog = Common.UI.Window.extend(_.extend({
        options: {
            width: 520,
            cls: 'modal-dlg editing-error-modal',
            buttons: [
                {value: 'save', caption: 'Save a Copy...', primary: true},
                {value: 'close', caption: 'Close'}
            ]
        },

        initialize: function (options) {
            options = options || {};
            this.report = options.report || '';
            this.onSave = options.onSave;
            this.closeCallback = options.onClose;

            var strings = _.extend({
                title: 'ElixirOffice',
                text: 'Sorry, ElixirOffice ran into a problem with this document.',
                text2: 'Your changes are kept. Save a copy of the document now, then close and reopen it.',
                save: 'Save a Copy...',
                close: 'Close',
                details: 'Show details',
                copy: 'Copy details',
                report: 'Report this problem...'
            });
            // A missing translation keeps the English default instead of an empty string
            _.each(options.strings || {}, function (value, key) {
                if (value) strings[key] = value;
            });

            this.template = [
                '<div class="box">',
                    '<p class="message">' + _.escape(strings.text) + '</p>',
                    '<p class="message secondary">' + _.escape(strings.text2) + '</p>',
                    '<button type="button" class="details-toggle">' + _.escape(strings.details) + '</button>',
                    '<div class="details">',
                        '<textarea class="details-text" readonly spellcheck="false"></textarea>',
                        '<div class="details-actions">',
                            '<button type="button" class="dlg-btn details-copy">' + _.escape(strings.copy) + '</button>',
                            '<button type="button" class="dlg-btn details-report">' + _.escape(strings.report) + '</button>',
                        '</div>',
                    '</div>',
                '</div>',
                '<div class="separator horizontal"></div>'
            ].join('');

            _.extend(this.options, {
                title: strings.title,
                buttons: [
                    {value: 'save', caption: strings.save, primary: true},
                    {value: 'close', caption: strings.close}
                ]
            }, options);

            this.options.tpl = _.template(this.template)(this.options);
            Common.UI.Window.prototype.initialize.call(this, this.options);
            this.on('close', _.bind(this.onClose, this));
        },

        render: function () {
            Common.UI.Window.prototype.render.call(this);

            this.getChild().find('.details-text').val(this.report);
            this.getChild().find('.details-toggle').on('click', _.bind(this.onToggleDetails, this));
            this.getChild().find('.details-copy').on('click', _.bind(this.onCopyDetails, this));
            this.getChild().find('.details-report').on('click', _.bind(this.onReportProblem, this));
            this.getChild().find('.dlg-btn').on('click', _.bind(this.onButtonClick, this));
        },

        getFocusedComponents: function () {
            return this.getFooterButtons();
        },

        onToggleDetails: function () {
            var details = this.getChild().find('.details');
            details.toggle();
        },

        onCopyDetails: function () {
            var textarea = this.getChild().find('.details-text')[0];
            if (navigator.clipboard && navigator.clipboard.writeText) {
                navigator.clipboard.writeText(this.report);
            } else {
                textarea.select();
                document.execCommand('copy');
            }
        },

        onReportProblem: function () {
            var url = ProblemReport.issueUrl(this.report);
            if (window.eoDesktop && window.eoDesktop.openExternal) {
                window.eoDesktop.openExternal(url);
            } else {
                window.open(url, '_blank', 'noopener');
            }
        },

        onButtonClick: function (event) {
            var target = $(event.currentTarget);
            if (target.hasClass('details-copy') || target.hasClass('details-report')) {
                return;
            }

            var value = target.attr('value');
            if (value === 'save' && this.onSave) {
                this.onSave();
            }

            this.close();
        },

        onClose: function () {
            if (this.closeCallback) {
                this.closeCallback();
            }
        }
    }, Common.Views.EditingErrorDialog || {}));

    return Common.Views.EditingErrorDialog;
});
