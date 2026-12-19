/*
 * (c) Copyright ElixirOffice contributors.
 * SPDX-License-Identifier: Apache-2.0
 */
define([
    'core',
    'common/main/lib/util/utils',
    'documenteditor/main/app/controller/Viewport'
], function () {
    'use strict';

    DE.Controllers.Focus = Backbone.Controller.extend({
        className: 'DE.Controllers.Focus',

        initialize: function () {
            this.active = false;
            this.saved = null;
            this.revealed = false;
            this.onMouseMove = this.onMouseMove.bind(this);
            this.onKeyDown = this.onKeyDown.bind(this);
            this.onFullscreenChange = this.onFullscreenChange.bind(this);
        },

        toggle: function () {
            if (this.active) {
                this.leave();
            } else {
                this.enter();
            }
        },

        enter: function () {
            if (this.active) return;

            var viewport = DE.getController('Viewport');
            var toolbar = DE.getController('Toolbar');
            var toolbarView = toolbar && toolbar.view;
            var leftMenu = DE.getController('LeftMenu');
            var rightMenu = DE.getController('RightMenu');
            var leftView = leftMenu && leftMenu.view;
            var rightView = rightMenu && rightMenu.view;

            this.saved = {
                tab: toolbarView && toolbarView.currentTab,
                folded: toolbarView && toolbarView.isFolded,
                leftMenu: leftView && leftView.isVisible(),
                rightMenu: rightView && rightView.isVisible()
            };

            this.active = true;
            this.revealed = false;
            document.body.classList.add('elx-focus');
            this.updateButtons(true);

            if (leftView && leftView.isVisible()) leftView.hide();
            if (rightView && rightView.isVisible()) rightView.hide();

            document.addEventListener('mousemove', this.onMouseMove);
            document.addEventListener('keydown', this.onKeyDown);
            document.addEventListener('fullscreenchange', this.onFullscreenChange);

            if (document.documentElement.requestFullscreen) {
                Promise.resolve(document.documentElement.requestFullscreen()).catch(function () {});
            }

            this.resize();
        },

        leave: function () {
            if (!this.active) return;

            this.active = false;
            document.body.classList.remove('elx-focus');
            document.body.classList.remove('elx-focus-ribbon');
            this.revealed = false;
            this.updateButtons(false);

            document.removeEventListener('mousemove', this.onMouseMove);
            document.removeEventListener('keydown', this.onKeyDown);
            document.removeEventListener('fullscreenchange', this.onFullscreenChange);

            if (document.fullscreenElement) {
                Promise.resolve(document.exitFullscreen()).catch(function () {});
            }

            var saved = this.saved || {};
            this.saved = null;

            var toolbar = DE.getController('Toolbar');
            var toolbarView = toolbar && toolbar.view;
            if (toolbarView) {
                if (saved.tab && toolbarView.setTab) toolbarView.setTab(saved.tab);
                if (toolbarView.isFolded !== saved.folded) {
                    if (saved.folded) toolbarView.collapse();
                    else toolbarView.expand();
                }
            }

            var leftMenu = DE.getController('LeftMenu');
            var rightMenu = DE.getController('RightMenu');
            if (saved.leftMenu && leftMenu && leftMenu.view && leftMenu.view.show) leftMenu.view.show();
            if (saved.rightMenu && rightMenu && rightMenu.view && rightMenu.view.show) rightMenu.view.show();

            this.resize();
        },

        isToolbarOpen: function () {
            var toolbar = DE.getController('Toolbar');
            var toolbarView = toolbar && toolbar.view;
            if (!toolbarView) return false;

            return Object.keys(toolbarView).some(function (key) {
                var control = toolbarView[key];
                return control && control.menu && control.menu.isVisible && control.menu.isVisible();
            });
        },

        onMouseMove: function (event) {
            if (!this.active) return;

            // Hidden ribbon: the top edge of the window reveals it (its own box is empty
            // while hidden). Revealed ribbon: it stays while the pointer is over it.
            var shouldReveal = event.clientY <= 6;
            if (!shouldReveal && this.revealed) {
                var toolbar = document.getElementById('toolbar');
                var rect = toolbar && toolbar.getBoundingClientRect();
                shouldReveal = !!rect && rect.height > 0 &&
                    event.clientX >= rect.left && event.clientX <= rect.right &&
                    event.clientY <= rect.bottom;
            }

            if (!shouldReveal && this.isToolbarOpen()) shouldReveal = true;
            if (shouldReveal === this.revealed) return;

            this.revealed = shouldReveal;
            document.body.classList.toggle('elx-focus-ribbon', shouldReveal);
            this.resize();
        },

        onKeyDown: function (event) {
            if (event.key === 'Escape' || event.keyCode === 27) {
                event.preventDefault();
                event.stopPropagation();
                this.leave();
            }
        },

        onFullscreenChange: function () {
            if (!document.fullscreenElement) this.leave();
        },

        updateButtons: function (pressed) {
            var ribbonTabs = DE.getController('RibbonTabs');
            var statusbar = DE.getController('Statusbar');

            if (ribbonTabs && ribbonTabs.view && ribbonTabs.view.btnViewFocus) {
                ribbonTabs.view.btnViewFocus.toggle(pressed, true);
            }
            var statusView = statusbar && (statusbar.statusbar || statusbar.view);
            if (statusView && statusView.btnFocus) {
                statusView.btnFocus.toggle(pressed, true);
            }
        },

        resize: function () {
            Common.NotificationCenter.trigger('layout:changed', 'toolbar');
            Common.NotificationCenter.trigger('layout:changed', 'statusbar');
            Common.NotificationCenter.trigger('window:resize');
        }
    });
});
