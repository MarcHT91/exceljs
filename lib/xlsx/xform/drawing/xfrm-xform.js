const BaseXform = require('../base-xform');
const OffXform = require('./off');
const ExtXform = require('./ext');

// DocumentFormat.OpenXml.Drawing.Transform2D
class XfrmXform extends BaseXform {
  constructor() {
    super();

    this.map = {
      'a:ext': new ExtXform(),
      'a:off': new OffXform(),
    };
  }

  get tag() {
    return 'a:xfrm';
  }

  prepare(model, options) {}

  render(xmlStream, model) {
    xmlStream.openNode(this.tag, {
      rot: model.rotation ? model.rotation * 60000 : undefined,
      flipH: model.horizontalFlip ? '1' : undefined,
      flipV: model.verticalFlip ? '1' : undefined,
    });
    if (model.ext || model.off) {
      // picture with media properties (exceljs/exceljs#2049)
      this.map['a:ext'].render(xmlStream, model);
      this.map['a:off'].render(xmlStream, model);
    } else {
      // default transform: shapes (exceljs/exceljs#2601) and pictures without
      // explicit media properties require off/ext children
      xmlStream.leafNode('a:off', {x: 0, y: 0});
      xmlStream.leafNode('a:ext', {cx: 0, cy: 0});
    }
    xmlStream.closeNode();
  }

  parseOpen(node) {
    if (this.parser) {
      this.parser.parseOpen(node);
      return true;
    }
    switch (node.name) {
      case this.tag:
        this.model = {
          rot: node.attributes.rot ? parseInt(node.attributes.rot, 10) / 60000 : undefined,
          rotation: node.attributes.rot ? parseInt(node.attributes.rot, 10) / 60000 : undefined,
          horizontalFlip: node.attributes.flipH ? node.attributes.flipH === '1' : undefined,
          verticalFlip: node.attributes.flipV ? node.attributes.flipV === '1' : undefined,
        };
        break;
      default:
        this.parser = this.map[node.name];
        if (this.parser) {
          this.parser.parseOpen(node);
        }
        break;
    }
    return true;
  }

  parseText() {}

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case this.tag:
        return false;
      default:
        return true;
    }
  }
}

module.exports = XfrmXform;
