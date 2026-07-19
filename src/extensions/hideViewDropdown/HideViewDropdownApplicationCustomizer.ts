import { override } from '@microsoft/decorators';

import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';
import {
  SPHttpClient,
  SPHttpClientResponse
} from '@microsoft/sp-http';

export interface IHideViewDropdownApplicationCustomizerProperties {
}

export default class HideViewDropdownApplicationCustomizer
  extends BaseApplicationCustomizer<
    IHideViewDropdownApplicationCustomizerProperties
  > {

  private readonly _targetListId: string =
    '26f4e051-dcea-4488-ae0a-67993c9577a2';

  private readonly _targetListUrl: string =
    '/gm/lists/view control test';

  private readonly _styleId: string =
    'hide-view-dropdown-style';

  private readonly _hiddenAttribute: string =
    'data-hide-view-dropdown-hidden';

  private _observer: MutationObserver = null;

  private _roleLabel: string = '';

  private _allowedFields: string[] = [];

  private readonly _roleElementId: string =
    'view-control-role-label';

  @override
  public onInit(): Promise<void> {

    this.context.application.navigatedEvent.add(
      this,
      this._applyCustomization
    );

    return this._loadUserRole().then(
      (): void => {
        this._applyCustomization();
      }
    );
  }

  private _applyCustomization(): void {

    if (!this.context.pageContext.list) {
      this._removeCustomization();
      return;
    }

    var currentListId: string = '';

    if (this.context.pageContext.list.id) {
      currentListId =
        this._normalizeGuid(
          this.context.pageContext.list.id.toString()
        );
    }

    var currentListUrl: string =
      this._normalizeListUrl(
        this.context.pageContext.list.serverRelativeUrl
      );

    if (
      currentListId !== this._targetListId &&
      currentListUrl !== this._targetListUrl
    ) {
      this._removeCustomization();
      return;
    }

    this._addHideStyle();
    this._hideViewSelector();
    this._applyRoleView();
    this._startObserver();
  }

  private _loadUserRole(): Promise<void> {

    var url: string =
      this.context.pageContext.web.absoluteUrl +
      "/_api/web/currentuser/groups?$select=Title";

    return this.context.spHttpClient.get(
      url,
      SPHttpClient.configurations.v1
    ).then(
      (response: SPHttpClientResponse): Promise<any> => {
        if (!response.ok) {
          throw new Error('Unable to read current user groups.');
        }
        return response.json();
      }
    ).then(
      (data: any): void => {
        var groups: any[] = data.value ||
          (data.d && data.d.results) || [];
        var names: string[] = groups.map(
          (group: any): string => {
            return (group.Title || '').toLowerCase();
          }
        );

        // Least-privilege role wins if a user belongs to several groups.
        if (names.indexOf('gm secretaries') >= 0) {
          this._roleLabel = 'GM Secretaries';
          this._allowedFields = ['Title', 'Status'];
        } else if (names.indexOf('gm office managers') >= 0) {
          this._roleLabel = 'Office Manager';
          this._allowedFields = [
            'Title', 'Department', 'Status', 'Modified', 'Created'
          ];
        } else if (names.indexOf('gm hods') >= 0) {
          this._roleLabel = 'HOD';
          this._allowedFields = ['Title', 'Department', 'Status'];
        }
      }
    ).catch(
      (error: Error): void => {
        console.warn('HideViewDropdown: ' + error.message);
      }
    );
  }

  private _normalizeGuid(value: string): string {

    if (!value) {
      return '';
    }

    return value
      .replace('{', '')
      .replace('}', '')
      .toLowerCase();
  }

  private _normalizeListUrl(value: string): string {

    if (!value) {
      return '';
    }

    return value
      .replace(/%20/gi, ' ')
      .replace(/\\/g, '/')
      .replace(/\/+$/, '')
      .toLowerCase();
  }

  private _normalizeText(value: string): string {

    return value
      .replace(/\s+/g, ' ')
      .trim()
      .toLowerCase();
  }

  private _addHideStyle(): void {

    if (document.getElementById(this._styleId)) {
      return;
    }

    var style: HTMLStyleElement =
      document.createElement('style');

    style.id = this._styleId;

    style.textContent =
      '[data-automationid*="viewSelector"],' +
      '[data-automation-id*="viewSelector"],' +
      'button[title="Main View"],' +
      'button[aria-label*="Main View"],' +
      '[role="button"][title="Main View"],' +
      '[role="button"][aria-label*="Main View"] {' +
      'display: none !important;' +
      '}' +
      '#' + this._roleElementId + ' {' +
      'display:inline-flex;align-items:center;' +
      'height:32px;padding:0 14px;margin:4px 8px;' +
      'background:#0078d4;color:#fff;font-weight:600;' +
      'border-radius:2px;' +
      '}';

    document.head.appendChild(style);
  }

  private _applyRoleView(): void {

    if (!this._roleLabel || this._allowedFields.length === 0) {
      return;
    }

    this._showRoleLabel();
    this._hideDisallowedColumns();
  }

  private _showRoleLabel(): void {

    var existing: HTMLElement =
      document.getElementById(this._roleElementId);

    if (existing) {
      existing.textContent = this._roleLabel;
      return;
    }

    var bar: Element = document.querySelector(
      '[data-automation-id="commandBar"], ' +
      '[data-automationid="commandBar"], .ms-CommandBar'
    );

    if (!bar) {
      return;
    }

    var label: HTMLSpanElement = document.createElement('span');
    label.id = this._roleElementId;
    label.textContent = this._roleLabel;
    label.setAttribute('role', 'status');
    bar.insertBefore(label, bar.firstChild);
  }

  private _hideDisallowedColumns(): void {

    var headers: NodeListOf<Element> = document.querySelectorAll(
      '[role="columnheader"], th'
    );

    for (var i: number = 0; i < headers.length; i++) {
      var header: HTMLElement = headers[i] as HTMLElement;
      var fieldName: string = this._getFieldName(header);

      if (!fieldName || this._isAllowedField(fieldName)) {
        continue;
      }

      header.style.setProperty('display', 'none', 'important');

      var columnIndex: string =
        header.getAttribute('aria-colindex') || '';

      if (columnIndex) {
        var cells: NodeListOf<Element> = document.querySelectorAll(
          '[role="gridcell"][aria-colindex="' + columnIndex + '"]'
        );
        for (var j: number = 0; j < cells.length; j++) {
          (cells[j] as HTMLElement).style.setProperty(
            'display', 'none', 'important'
          );
        }
      } else if (header.parentElement) {
        var headerCells: HTMLCollection = header.parentElement.children;
        var position: number = -1;
        for (var k: number = 0; k < headerCells.length; k++) {
          if (headerCells[k] === header) {
            position = k + 1;
          }
        }
        if (position > 0) {
          var tableCells: NodeListOf<Element> = document.querySelectorAll(
            'tr > td:nth-child(' + position + ')'
          );
          for (var m: number = 0; m < tableCells.length; m++) {
            (tableCells[m] as HTMLElement).style.setProperty(
              'display', 'none', 'important'
            );
          }
        }
      }
    }
  }

  private _getFieldName(element: HTMLElement): string {
    return element.getAttribute('data-automation-key') ||
      element.getAttribute('data-item-key') ||
      element.getAttribute('data-field') ||
      element.getAttribute('name') ||
      element.getAttribute('title') ||
      this._normalizeText(element.textContent || '');
  }

  private _isAllowedField(value: string): boolean {
    var normalized: string = this._normalizeText(value);
    for (var i: number = 0; i < this._allowedFields.length; i++) {
      if (normalized === this._allowedFields[i].toLowerCase()) {
        return true;
      }
    }
    // Keep SharePoint's selection/action columns.
    return normalized === '' || normalized === 'select' ||
      normalized === 'selection' || normalized === 'type' ||
      normalized === 'attachments';
  }

  private _hideViewSelector(): void {

    var controls: NodeListOf<Element> =
      document.querySelectorAll(
        'button, [role="button"], [role="menuitem"], ' +
        '[aria-haspopup], [data-automationid*="view"], ' +
        '[data-automationid*="View"], ' +
        '[data-automation-id*="view"], ' +
        '[data-automation-id*="View"]'
      );

    for (
      var i: number = 0;
      i < controls.length;
      i++
    ) {
      var control: HTMLElement =
        controls[i] as HTMLElement;

      var text: string =
        this._normalizeText(
          control.textContent || ''
        );

      var title: string =
        this._normalizeText(
          control.getAttribute('title') || ''
        );

      var ariaLabel: string =
        this._normalizeText(
          control.getAttribute('aria-label') || ''
        );

      var automationId: string =
        this._normalizeText(
          control.getAttribute('data-automationid') ||
          control.getAttribute('data-automation-id') ||
          ''
        );

      var isViewSelector: boolean =
        automationId.indexOf('viewselector') >= 0 ||
        automationId.indexOf('viewswitcher') >= 0 ||
        this._isViewName(text) ||
        this._isViewName(title) ||
        this._isViewName(ariaLabel) ||
        ariaLabel.indexOf('view selector') >= 0 ||
        ariaLabel.indexOf('switch view') >= 0 ||
        ariaLabel.indexOf('view options') >= 0;

      if (isViewSelector) {
        this._hideElement(control);
      }
    }
  }

  private _isViewName(value: string): boolean {

    return value.indexOf('main view') === 0 ||
      value.indexOf('all items') === 0;
  }

  private _hideElement(element: HTMLElement): void {

    if (!element) {
      return;
    }

    element.setAttribute(
      this._hiddenAttribute,
      'true'
    );

    element.style.setProperty(
      'display',
      'none',
      'important'
    );
  }

  private _startObserver(): void {

    if (this._observer || !document.body) {
      return;
    }

    this._observer = new MutationObserver(
      (): void => {
        this._hideViewSelector();
        this._applyRoleView();
      }
    );

    this._observer.observe(
      document.body,
      {
        childList: true,
        subtree: true,
        characterData: true,
        attributes: true,
        attributeFilter: [
          'aria-label',
          'title',
          'data-automationid',
          'data-automation-id'
        ]
      }
    );
  }

  private _stopObserver(): void {

    if (this._observer) {
      this._observer.disconnect();
      this._observer = null;
    }
  }

  private _removeHideStyle(): void {

    var style: HTMLElement =
      document.getElementById(this._styleId);

    if (style && style.parentNode) {
      style.parentNode.removeChild(style);
    }
  }

  private _restoreHiddenElements(): void {

    var selector: string =
      '[' + this._hiddenAttribute + '="true"]';

    var hiddenElements: NodeListOf<Element> =
      document.querySelectorAll(selector);

    for (
      var i: number = 0;
      i < hiddenElements.length;
      i++
    ) {
      var element: HTMLElement =
        hiddenElements[i] as HTMLElement;

      element.style.removeProperty('display');

      element.removeAttribute(
        this._hiddenAttribute
      );
    }
  }

  private _removeCustomization(): void {

    this._stopObserver();
    this._removeHideStyle();
    this._restoreHiddenElements();

    var roleLabel: HTMLElement =
      document.getElementById(this._roleElementId);
    if (roleLabel && roleLabel.parentNode) {
      roleLabel.parentNode.removeChild(roleLabel);
    }
  }

  @override
  public onDispose(): void {

    this.context.application.navigatedEvent.remove(
      this,
      this._applyCustomization
    );

    this._removeCustomization();
  }
}
