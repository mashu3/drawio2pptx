/**
 * Shapes in the form of the shape scripts of draw.io. They are made for these tests and contain nothing of draw.io.
 */

//********************************************************************** paths, colors, sizes
function TestPaths(bounds, fill, stroke, strokewidth)
{
  mxShape.call(this);
  this.bounds = bounds;
  this.strokewidth = (strokewidth != null) ? strokewidth : 1;
};

mxUtils.extend(TestPaths, mxShape);

TestPaths.prototype.cst = { PATHS : 'mxgraph.electrical.test.paths', SIZE : 0x10 };

TestPaths.prototype.customProperties = [
  {name: 'inner', dispName: 'Inner', type: 'float', defVal: 0.5}
];

TestPaths.prototype.paintVertexShape = function(c, x, y, w, h)
{
  c.translate(x, y);
  var size = Math.max(0, Math.min(w, parseFloat(mxUtils.getValue(this.style, 'size', this.cst.SIZE))));
  c.begin();
  c.moveTo(size, 0);
  c.lineTo(w, 0);
  c.quadTo(w, h * 0.5, w - size, h);
  c.arcTo(size, size, 0, 0, 1, 0, h - size);
  c.curveTo(0, h * 0.6, size, h * .4, 0, size);
  c.close();
  c.fillAndStroke();
  c.setShadow(false);
  this.foreground(c, w, h, size);
};

TestPaths.prototype.foreground = function(c, w, h, size)
{
  // Without "begin", lines after a box are not drawn
  c.setFillColor(mxUtils.getValue(this.style, 'fillColor2', '#ffcc00'));
  c.setStrokeColor('none');
  c.rect(w * 0.3, h * 0.3, w * 0.2, h * 0.4);
  c.fill();
  c.moveTo(0, 0);
  c.lineTo(w, h);
  c.stroke();

  c.setStrokeColor('#cc0000');
  c.setStrokeWidth(2);
  c.setDashed(true);
  c.save();
  c.setAlpha(0.5);
  c.roundrect(w * 0.6, h * 0.3, w * 0.2, h * 0.4, 5, 8);
  c.fillAndStroke();
  c.restore();
  c.ellipse(w * 0.62, h * 0.4, w * 0.1, h * 0.2);
  c.stroke();
};

mxCellRenderer.registerShape(TestPaths.prototype.cst.PATHS, TestPaths);

// What fails while the script is loaded does not matter for the other shapes
Graph.handleFactory[TestPaths.prototype.cst.PATHS] = function(state)
{
  return [];
}

//********************************************************************** a class based on another one, and most of the language
function TestLanguage()
{
  TestPaths.call(this, null, null, null, 3);
};

mxUtils.extend(TestLanguage, TestPaths);

TestLanguage.prototype.foreground = function(c, w, h, size)
{
  TestPaths.prototype.foreground.apply(this, arguments);
  var words = [], kinds = {first: 1, 'second': 2, third: function(n) { return n * 3; }};

  for (var key in kinds)
  {
    words.push(key.charAt(0).toUpperCase() + key.substring(1, 3));
  }

  var i = 0, total = 0;

  while (true)
  {
    if (++i > 10) break;
    if (i % 2 == 0 || i === 7) continue;
    total += i;
  }

  do { total--; } while (total > 15);

  switch (this.style['kind'])
  {
    case 'a':
      total = 1;
    case 'b':
      total += 100;
      break;
    default:
      total *= 2;
  }

  try
  {
    missing.value = 1;
  }
  catch (e)
  {
    words[4] = typeof e;
  }

  const add = (a, b) => a + b;
  let area = [w, h].concat([1]).length > 2 ? add(parseInt('1F', 16), parseInt('12px')) : NaN;
  words.push(total, area, (0.1 + 0.2).toFixed(2), isNaN('x'), late === undefined, Math.random() < 1);
  var late = 'defined later';
  c.setFontSize(8);
  c.setFontColor('#003366');
  c.text(w / 2, h / 2, 0, 0, words.join(' '), mxConstants.ALIGN_CENTER, mxConstants.ALIGN_MIDDLE, 0, null, 0, 0, 0);
};

mxCellRenderer.registerShape('mxgraph.electrical.test.language', TestLanguage);

//********************************************************************** gradients and texts
function TestGradients() { mxShape.call(this); };
mxUtils.extend(TestGradients, mxShape);

TestGradients.prototype.paintBackground = function(c, x, y, w, h)
{
  c.setGradient('#ffffff', '#0066cc', x, y, w, h, mxConstants.DIRECTION_SOUTH, 1, 1);
  c.rect(x, y, w, h);
  c.fillAndStroke();
};

TestGradients.prototype.paintForeground = function(c, x, y, w, h)
{
  c.setGradient('#ff0000', '#ffff00', 0, 0, 0, 0, mxConstants.DIRECTION_EAST, 0.9, 0.1);
  c.ellipse(x + 10, y + 10, w * 0.4, h * 0.4);
  c.fill();
  c.setGradient('#ff0000', '#ffff00', 0, 0, 0, 0, mxConstants.DIRECTION_NORTH);
  c.ellipse(x + 10, y + h * 0.5, w * 0.4, h * 0.4);
  c.fill();
  c.setFontStyle(mxConstants.FONT_BOLD + mxConstants.FONT_UNDERLINE);
  c.setFontFamily('Verdana, sans-serif');
  c.setFontSize(mxUtils.getValue(this.style, mxConstants.STYLE_FONTSIZE, '20'));
  c.text(x + w - 5, y + 5, 0, 0, 'right\ntop', mxConstants.ALIGN_RIGHT, mxConstants.ALIGN_TOP, 0, null, 0, 0, 0);
  c.setFontStyle(0);
  c.text(x + w - 5, y + h - 5, 0, 0, 'upwards', mxConstants.ALIGN_LEFT, mxConstants.ALIGN_BOTTOM, 0, null, 0, 0, -90);
  var size = mxUtils.getSizeForString('upwards', 10, null);
  c.setFillColor('#339933');
  c.rect(x + 2, y + h - 6, size.width, 4);
  c.fill();
};

mxCellRenderer.registerShape('mxgraph.electrical.test.gradients', TestGradients);

//********************************************************************** stencils and other shapes inside of a shape
function TestSymbols() { mxShape.call(this); };
mxUtils.extend(TestSymbols, mxShape);

TestSymbols.prototype.paintVertexShape = function(c, x, y, w, h)
{
  c.rect(x, y, w, h);
  c.fillAndStroke();
  var icon = mxStencilRegistry.getStencil(mxUtils.getValue(this.state.style, 'resIcon', ''));

  if (icon != null)
  {
    c.setFillColor('#ff8000');
    icon.drawShape(c, this, x + 5, y + 5, w * 0.3, h * 0.5);
  }

  for (var n = 0; this.style['symbol' + n] != null; n++)
  {
    var type = mxCellRenderer.defaultShapes[this.style['symbol' + n]];

    if (type != null)
    {
      c.save();
      var shape = new type();
      shape.style = mxUtils.clone(this.style);
      shape.direction = this.style['symbol' + n + 'Direction'];
      shape.updateTransform(c, x + w * 0.4 + n * 30, y + 10, 30, 20);
      c.setFillColor('#99ccff');
      shape.paintVertexShape(c, x + w * 0.4 + n * 30, y + 10, 30, 20);
      c.restore();
    }
  }

  var parent = this.state.view.getState(this.state.view.graph.model.getParent(this.state.cell));
  c.setFontSize(9);
  c.text(x + 5, y + h - 5, 0, 0, this.state.view.graph.getLabel(this.state.cell).length + ' ' +
    mxUtils.getValue(parent.style, 'containerName', 'none'), 'left', 'bottom');
};

mxCellRenderer.registerShape('mxgraph.electrical.test.symbols', TestSymbols);

//********************************************************************** only a path
function TestActor() { mxActor.call(this); };
mxUtils.extend(TestActor, mxActor);

TestActor.prototype.redrawPath = function(c, x, y, w, h)
{
  c.moveTo(0, 0);
  c.lineTo(w, h / 2);
  c.lineTo(0, h);
  c.close();
  c.end();
};

mxCellRenderer.registerShape('mxgraph.electrical.test.actor', TestActor);

//********************************************************************** shapes that cannot be drawn
function TestEndless() { mxShape.call(this); };
mxUtils.extend(TestEndless, mxShape);
TestEndless.prototype.paintVertexShape = function(c) { while (true) { c.begin(); } };
mxCellRenderer.registerShape('mxgraph.electrical.test.endless', TestEndless);

function TestForbidden() { mxShape.call(this); };
mxUtils.extend(TestForbidden, mxShape);
TestForbidden.prototype.paintVertexShape = function(c) { window.location = 'https://example.com'; };
mxCellRenderer.registerShape('mxgraph.electrical.test.forbidden', TestForbidden);
