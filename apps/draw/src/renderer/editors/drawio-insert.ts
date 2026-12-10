// Runs in the bundled draw.io page, with its native graph and MathJax engine.
export const DRAWIO_INSERT_SOURCE = String.raw`function (ui) {
  var graph = ui.editor.graph;
  var model = graph.getModel();
  var chinese = (window.mxLanguage || '').indexOf('zh') === 0;
  function t(en, zh) { return chinese ? zh : en; }
  function chooseShape() {
    ui.showError(mxResources.get('error'), t('Select one editable shape or text box first.', '请先选中一个可编辑的图形或文本框。'));
  }
  function getSelection() {
    return graph.getSelectionCells().filter(function (cell) {
      return (model.isVertex(cell) || model.isEdge(cell)) && graph.isCellEditable(cell);
    });
  }
  function labelFormula(tex) {
    return '\\(' + tex + '\\)';
  }
  function stripDelimiters(input) {
    var text = input.trim();
    var wrappers = [['\\(', '\\)'], ['\\[', '\\]'], ['$$', '$$']];
    for (var i = 0; i < wrappers.length; i++) {
      var pair = wrappers[i];
      if (text.indexOf(pair[0]) === 0 && text.slice(-pair[1].length) === pair[1]) {
        return text.slice(pair[0].length, -pair[1].length).trim();
      }
    }
    return text;
  }
  function insertEquation() {
    if (!graph.isEnabled()) return;
    graph.stopEditing(false);
    var selected = getSelection();
    if (graph.getSelectionCount() > 0 && (graph.getSelectionCount() !== 1 || selected.length !== 1)) {
      chooseShape();
      return;
    }
    var target = selected[0];
    var original = target ? graph.convertValueToString(target) : '';
    var start = original.lastIndexOf('\\(');
    var editing = start >= 0 && original.trim().slice(-2) === '\\)';
    var root = model.getRoot();
    var content = document.createElement('div');
    content.className = 'go-equation';
    var heading = document.createElement('h2');
    heading.textContent = t('Equation', '插入方程式');
    content.appendChild(heading);
    var label = document.createElement('label');
    label.htmlFor = 'go-equation-input';
    label.textContent = t('LaTeX formula', 'LaTeX 方程式');
    content.appendChild(label);
    var input = document.createElement('textarea');
    input.id = label.htmlFor;
    input.spellcheck = false;
    input.rows = 3;
    input.maxLength = 4000;
    input.placeholder = '\\frac{a}{b}';
    if (editing) {
      var decoded = document.createElement('template');
      decoded.innerHTML = original.trim().slice(start + 2, -2);
      input.value = decoded.content.textContent;
    }
    content.appendChild(input);
    var examples = document.createElement('div');
    examples.className = 'go-equation-examples';
    [
      [t('Fraction', '分式'), '\\frac{a}{b}'],
      [t('Square root', '根式'), '\\sqrt{x}'],
      [t('Sum', '求和'), '\\sum_{i=1}^{n} i'],
      [t('Integral', '积分'), '\\int_{0}^{1} x^2\\,dx']
    ].forEach(function (example) {
      var button = mxUtils.button(example[0], function () {
        input.setRangeText(example[1], input.selectionStart, input.selectionEnd, 'end');
        input.focus();
        renderPreview();
      });
      button.type = 'button';
      examples.appendChild(button);
    });
    content.appendChild(examples);
    var preview = document.createElement('div');
    preview.className = 'go-equation-preview';
    preview.setAttribute('aria-label', t('Equation preview', '方程式预览'));
    content.appendChild(preview);
    var error = document.createElement('div');
    error.className = 'go-equation-error';
    error.setAttribute('role', 'status');
    content.appendChild(error);
    var engineReady = false;
    var timer;
    var dialog = new CustomDialog(ui, content, function () {
      var tex = stripDelimiters(input.value);
      if (root !== model.getRoot() || (target && !model.contains(target))) {
        return t('The target changed. Reopen the equation editor.', '目标已更改，请重新打开方程式编辑器。');
      }
      if (!target && graph.isCellLocked(graph.getDefaultParent())) {
        return t('Unlock the current layer to insert an equation.', '请解锁当前图层后插入方程式。');
      }
      var formula = mxUtils.htmlEntities(labelFormula(tex), false);
      model.beginUpdate();
      try {
        if (!ui.isMathEnabled()) {
          var change = new ChangePageSetup(ui);
          change.ignoreColor = true;
          change.ignoreImage = true;
          change.mathEnabled = true;
          model.execute(change);
        }
        if (target) {
          var html = original;
          if (editing) html = html.slice(0, start);
          else if (!graph.isHtmlLabel(target)) html = mxUtils.htmlEntities(html).replace(/\n/g, '<br>');
          graph.setCellStyles('html', '1', [target]);
          graph.cellLabelChanged(target, html + (!editing && html ? '<br>' : '') + formula);
        } else {
          var point = graph.getCenterInsertPoint(new mxRectangle(0, 0, 150, 48));
          target = graph.insertVertex(graph.getDefaultParent(), null, formula, point.x, point.y, 150, 48,
            Editor.defaultTextStyle + 'fontSize=18;');
          graph.setSelectionCell(target);
          graph.scrollCellToVisible(target);
        }
        graph.updateMathCellSizes();
      } finally {
        model.endUpdate();
      }
    }, null, t('Insert', '插入'), null, null, false, null, true, null, '16px');
    function renderPreview() {
      window.clearTimeout(timer);
      var tex = stripDelimiters(input.value);
      dialog.okButton.disabled = true;
      error.textContent = '';
      if (!engineReady) return;
      DrawioMathJax.typesetClear([preview]);
      preview.textContent = tex ? labelFormula(tex) : t('Preview appears here', '方程式预览');
      if (!tex) return;
      try {
        DrawioMathJax.typeset([preview]);
        if (!preview.querySelector('mjx-container') ||
            preview.querySelector('mjx-merror, [data-mml-node="merror"], [data-mjx-error]')) {
          throw new Error('invalid formula');
        }
        dialog.okButton.disabled = false;
      } catch (e) {
        DrawioMathJax.typesetClear([preview]);
        preview.textContent = t('Preview unavailable', '暂无预览');
        error.textContent = t('Check the LaTeX syntax.', '请检查 LaTeX 语法。');
      }
    }
    input.addEventListener('input', function () {
      dialog.okButton.disabled = true;
      error.textContent = '';
      window.clearTimeout(timer);
      timer = window.setTimeout(renderPreview, 140);
    });
    dialog.container.setAttribute('aria-label', heading.textContent);
    dialog.okButton.disabled = true;
    preview.textContent = t('Loading equation preview…', '正在加载方程式预览…');
    ui.showDialog(dialog.container, 470, 330, true, true, function () {
      window.clearTimeout(timer);
      if (engineReady) DrawioMathJax.typesetClear([preview]);
    });
    input.focus();
    if (typeof Editor.loadMath === 'function') {
      Editor.loadMath(function () {
        if (!content.isConnected) return;
        engineReady = typeof DrawioMathJax.typeset === 'function';
        if (engineReady) renderPreview();
        else preview.textContent = t('The equation renderer could not load.', '无法加载方程式渲染器。');
      });
    } else {
      preview.textContent = t('The equation renderer is unavailable.', '方程式渲染器不可用。');
    }
  }
  ui.actions.addAction('genofficeEquation', insertEquation);
  ui.actions.addAction('genofficeLink', function () {
    var action = ui.actions.get(graph.getSelectionCount() ? 'editLink' : 'insertLink');
    if (action.isEnabled()) action.funct();
    else chooseShape();
  });
  ui.actions.addAction('genofficeAnnotation', function () {
    if (getSelection().length === 1 && graph.getSelectionCount() === 1) ui.actions.get('editNote').funct();
    else chooseShape();
  });
  var createPopup = ui.menus.createPopupMenu;
  ui.menus.createPopupMenu = function (menu, cell, event) {
    createPopup.call(this, menu, cell, event);
    if (graph.isEnabled() && (!cell || graph.isCellEditable(cell))) {
      menu.addSeparator();
      if (!cell) menu.addItem(t('Insert connector', '插入连线'), null, function () {
        ui.actions.get('insertEdge').funct(event);
      });
      menu.addItem(t('Insert equation…', '插入方程式…'), null, function () {
        if (cell && !graph.isCellSelected(cell)) graph.setSelectionCell(cell);
        insertEquation();
      });
    }
  };
}`
