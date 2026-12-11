import { DRAWIO_INSERT_SOURCE } from './drawio-insert'

export type DrawioMenuChecks = Partial<Record<string, boolean>>

/**
 * Injected into the same-origin draw.io iframe by DrawioFrame.
 *
 * draw.io's embed protocol has no "append cells" message (only whole-file
 * `load` and page `merge`), so a streaming insertion would either reset the
 * undo history or replace the page. This bridge captures the EditorUi
 * instance through a prototype hook and appends via `importXml`, which keeps
 * the existing document and adds one undo step per call.
 */
export const DRAWIO_BRIDGE_SOURCE = String.raw`
(function () {
  if (window.__genofficeBridgeInstalled) return;
  var installed = false;
  var queued = false;
  function send(payload) {
    try {
      (window.parent || window.opener).postMessage(JSON.stringify(payload), '*');
    } catch (error) {
      // The host may already be gone.
    }
  }
  function install(ui) {
    if (installed || !ui || !ui.editor || !ui.editor.graph) return;
    installed = true;
    window.__genofficeBridgeInstalled = true;
    window.__genofficeDrawioUi = ui;
    var graph = ui.editor.graph;
    function mountToolbar() {
      var toolbar = ui.sketchMainMenuElt;
      if (!toolbar) {
        window.setTimeout(mountToolbar, 50);
        return;
      }
      var mount = document.createElement('div');
      mount.id = 'genoffice-drawio-toolbar';
      toolbar.appendChild(mount);
      send({ event: 'genoffice:toolbarReady' });
    }
    var toolbarActions = ['undo', 'redo', 'toggleShapes', 'selectTool', 'handTool',
      'insertRectangle', 'insertEllipse', 'insertText', 'bold', 'italic', 'underline',
      'fontColor', 'fillColor', 'strokeColor', 'alignCellsLeft', 'fitWindow', 'format'];
    var styleFields = ['fontFamily', 'fontSize', 'strokeWidth', 'edgeStyle', 'endArrow'];
    var readFields = styleFields.concat(['fontColor', 'fillColor', 'strokeColor']);
    var queuedToolbarState = false;
    var lastToolbarState;
    var lastMenuChecks;
    function publishMenuChecks() {
      var checks = {};
      ['pageView', 'grid', 'guides', 'ruler', 'mathematicalTypesetting', 'layers', 'format',
        'pageTabs'].forEach(function (name) {
        var action = ui.actions.get(name);
        if (action) checks[name] = Boolean(action.isSelected());
      });
      var fingerprint = JSON.stringify(checks);
      if (fingerprint !== lastMenuChecks) {
        lastMenuChecks = fingerprint;
        send({ event: 'genoffice:menuChecks', checks: checks });
      }
    }
    var stream;
    function revealCells(cells) {
      if (!cells.length) return;
      stream.cells = stream.cells.concat(cells);
      var bounds = graph.getBoundingBox(stream.cells);
      var container = graph.container;
      var margin = 24;
      if (bounds && container.clientWidth > margin * 2 && container.clientHeight > margin * 2) {
        var fit = Math.min((container.clientWidth - margin * 2) / Math.max(1, bounds.width),
          (container.clientHeight - margin * 2) / Math.max(1, bounds.height));
        if (fit < 1 && graph.view.scale > 0.15) {
          graph.zoomTo(Math.max(0.15, graph.view.scale * fit));
          bounds = graph.getBoundingBox(stream.cells) || bounds;
        }
        container.scrollLeft = Math.max(bounds.x + bounds.width + margin - container.clientWidth,
          Math.min(container.scrollLeft, bounds.x - margin));
        container.scrollTop = Math.max(bounds.y + bounds.height + margin - container.clientHeight,
          Math.min(container.scrollTop, bounds.y - margin));
      }
      if (window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
      var now = performance.now();
      var delay = Math.min(Math.max(0, stream.nextReveal - now), 180);
      var step = Math.min(85, 550 / cells.length);
      cells.forEach(function (cell, index) {
        var state = graph.view.getState(cell);
        if (!state) return;
        [state.shape, state.text].forEach(function (part) {
          if (part && part.node && typeof part.node.animate === 'function') {
            part.node.animate([{ opacity: 0 }, { opacity: 1 }], {
              duration: 160, delay: delay + index * step, easing: 'ease-out', fill: 'backwards'
            });
          }
        });
      });
      stream.nextReveal = now + delay + cells.length * step;
    }
    function publishToolbarState() {
      if (queuedToolbarState) return;
      queuedToolbarState = true;
      window.setTimeout(function () {
        queuedToolbarState = false;
        var cells = graph.getSelectionCells();
        var model = graph.getModel();
        var edgeCells = cells.filter(function (cell) { return model.isEdge(cell); });
        var values = cells.map(function (cell) { return graph.getCellStyle(cell); });
        var edgeValues = edgeCells.map(function (cell) { return graph.getCellStyle(cell); });
        var styles = {};
        readFields.forEach(function (key) {
          var edgeField = key === 'edgeStyle' || key === 'endArrow';
          var stylesForField = edgeField ? edgeValues : values;
          var fallback = edgeField ? 'none' : key === 'strokeWidth' ? '1' : '';
          var value = stylesForField.length && (stylesForField[0][key] || fallback);
          if (value && stylesForField.every(function (style) {
            return String(style[key] || fallback) === String(value);
          })) styles[key] = String(value);
        });
        var state = {
          enabled: toolbarActions.filter(function (name) {
            if (name === 'alignCellsLeft' && cells.length < 2) return false;
            var action = ui.actions.get(name);
            return action && action.isEnabled();
          }),
          selected: cells.length,
          edges: edgeCells.length > 0,
          vertices: cells.some(function (cell) { return model.isVertex(cell); }),
          hand: Boolean(ui.actions.get('handTool').isSelected()),
          shapes: ui.hsplitPosition > 0,
          inspector: ui.formatWidth > 0,
          zoom: Math.round(graph.view.scale * 100),
          flags: values.length ? values.reduce(function (flags, style) {
            return flags & (Number(style.fontStyle) || 0);
          }, 7) : 0,
          styles: styles,
        };
        var fingerprint = JSON.stringify(state);
        if (fingerprint !== lastToolbarState) {
          lastToolbarState = fingerprint;
          send({ event: 'genoffice:toolbarState', state: state });
        }
      }, 0);
    }
    graph.getSelectionModel().addListener(mxEvent.CHANGE, publishToolbarState);
    ui.addListener('shapesPanelChanged', publishToolbarState);
    ui.addListener('formatWidthChanged', publishToolbarState);
    ['pageViewChanged', 'gridEnabledChanged', 'guidesEnabledChanged', 'rulerVisibleChanged',
      'mathEnabledChanged', 'layers', 'formatWidthChanged', 'tabContainerVisibleChanged'].forEach(function (name) {
      ui.addListener(name, publishMenuChecks);
    });
    ui.editor.addListener('fileLoaded', publishMenuChecks);
    ui.editor.addListener('pageSelected', publishMenuChecks);
    document.addEventListener('pointerdown', function () {
      send({ event: 'genoffice:canvasPointerDown' });
    }, true);
    graph.getModel().addListener(mxEvent.CHANGE, publishToolbarState);
    graph.view.addListener(mxEvent.SCALE, publishToolbarState);
    graph.view.addListener(mxEvent.SCALE_AND_TRANSLATE, publishToolbarState);
    ui.editor.undoManager.addListener(null, publishToolbarState);
    toolbarActions.forEach(function (name) {
      var action = ui.actions.get(name);
      if (action) action.addListener('stateChanged', publishToolbarState);
    });
    window.addEventListener('message', function (event) {
      if (event.source !== window.parent) return;
      var data;
      try {
        data = typeof event.data === 'string' ? JSON.parse(event.data) : event.data;
      } catch (error) {
        return;
      }
      if (!data) return;
      if (data.action === 'invokeAction') {
        publishToolbarState();
        window.setTimeout(publishMenuChecks, 0);
        return;
      }
      if (data.action === 'genoffice:readMenuChecks') {
        publishMenuChecks();
        return;
      }
      if (data.action === 'genoffice:toolbarAction') {
        var action = toolbarActions.indexOf(data.name) >= 0 && ui.actions.get(data.name);
        if (action && action.isEnabled()) action.funct();
        publishToolbarState();
        return;
      }
      if (data.action === 'genoffice:toolbarZoom') {
        if (Number.isFinite(data.value) && data.value > 0 && data.value <= 6400) {
          graph.zoomTo(data.value / 100, true);
        }
        publishToolbarState();
        return;
      }
      if (data.action === 'genoffice:toolbarStyle') {
        if (styleFields.indexOf(data.field) < 0 || typeof data.value !== 'string') return;
        graph.stopEditing(false);
        var edgeField = data.field === 'edgeStyle' || data.field === 'endArrow';
        var selection = graph.getEditableCells(graph.getSelectionCells()).filter(function (cell) {
          return !edgeField || graph.getModel().isEdge(cell);
        });
        if (selection.length) {
          graph.setCellStyles(data.field, data.value, selection);
          ui.fireEvent(new mxEventObject('styleChanged', 'keys', [data.field],
            'values', [data.value], 'cells', selection));
        }
        publishToolbarState();
        return;
      }
      if (data.action !== 'genoffice:import') return;
      var result = { ok: false };
      try {
        var model = graph.getModel();
        var doc = mxUtils.parseXml(data.xml);
        var codec = new mxCodec(doc);
        // Resolve endpoint ids against already-imported live cells so an edge
        // that arrives in a later delta binds to its earlier shape.
        codec.lookup = function (id) {
          return model.getCell(id);
        };
        var temp = new mxGraphModel();
        codec.decode(doc.documentElement, temp);
        var layer = temp.getChildAt(temp.getRoot(), 0);
        var decoded = (layer != null) ? temp.getChildren(layer).slice() : [];
        var clones = [];
        var byId = Object.create(null);
        var dx = data.dx || 0;
        var dy = data.dy || 0;
        if (typeof data.streamId === 'string') {
          var root = model.getRoot();
          if (!stream || stream.id !== data.streamId) {
            var bounds = graph.getGraphBounds();
            var right = (bounds.x + bounds.width) / graph.view.scale - graph.view.translate.x;
            stream = { id: data.streamId, root: root, cells: [], nextReveal: 0,
              dx: bounds.width > 0 ? Math.max(0, right) + 80 : 0 };
          }
          if (stream.root !== root) throw new Error('The diagram page changed during generation.');
          dx = stream.dx;
        }
        for (var index = 0; index < decoded.length; index++) {
          var source = decoded[index];
          var geometry = source.geometry ? source.geometry.clone() : null;
          if (geometry != null && (dx || dy)) {
            geometry.translate(dx, dy, source.edge);
          }
          // A fresh cell (parent null) makes the model record an addition, so
          // one Undo removes this batch instead of reparenting into a
          // discarded temporary model.
          var clone = new mxCell(source.value, geometry, source.style);
          clone.id = source.id;
          clone.vertex = source.vertex;
          clone.edge = source.edge;
          clone.visible = source.visible;
          clone.collapsed = source.collapsed;
          clone.connectable = source.connectable;
          clone.setParent(null);
          byId[source.id] = clone;
          clones.push(clone);
        }
        for (var link = 0; link < decoded.length; link++) {
          var origin = decoded[link];
          if (origin.source) {
            clones[link].source = byId[origin.source.id] || origin.source;
          }
          if (origin.target) {
            clones[link].target = byId[origin.target.id] || origin.target;
          }
        }
        model.beginUpdate();
        try {
          if (clones.length) {
            graph.addCells(clones, graph.getDefaultParent(), null, null, null, true);
          }
          result.ok = true;
        } finally {
          model.endUpdate();
        }
        if (typeof data.streamId === 'string') revealCells(clones);
      } catch (error) {
        result.error = String((error && error.message) || error);
      }
      send({ event: 'genoffice:import', requestId: data.requestId, result: result });
    });
    // Let the constructor return before the host starts sending work.
    window.setTimeout(function () {
      send({ event: 'genoffice:bridgeReady' });
      mountToolbar();
      (${DRAWIO_INSERT_SOURCE})(ui);
      publishMenuChecks();
      publishToolbarState();
    }, 0);
  }
  function hook() {
    var proto = window.EditorUi && window.EditorUi.prototype;
    if (!proto) return;
    var names = ['open', 'init', 'resetScrollbars', 'windowResized'];
    for (var index = 0; index < names.length; index++) {
      var name = names[index];
      var original = proto[name];
      if (typeof original !== 'function' || original.__genofficeCapture) continue;
      proto[name] = (function (fn) {
        var wrapped = function () {
          var result = fn.apply(this, arguments);
          install(this);
          return result;
        };
        wrapped.__genofficeCapture = true;
        return wrapped;
      })(original);
    }
  }
  function attach() {
    if (installed) return;
    try {
      hook();
      if (window.Draw && typeof window.Draw.loadPlugin === 'function' && !queued) {
        queued = true;
        window.Draw.loadPlugin(install);
      }
    } catch (error) {
      // draw.io is still booting; retry below.
    }
    if (!installed) window.setTimeout(attach, 50);
  }
  attach();
})();
`
