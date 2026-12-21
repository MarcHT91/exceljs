const BaseXform = require('../base-xform');
const OffXform = require('./off');
const ExtXform = require('./ext');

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
    if (model.shape) {
      xmlStream.openNode(this.tag, {rot: model.rotation * 60000});
      xmlStream.leafNode('a:off', {x: 0, y: 0});
      xmlStream.leafNode('a:ext', {cx: 0, cy: 0});
    } else {
      xmlStream.openNode(
        this.tag,
        model.rotation && {
          rot: model.rotation * 60000,
        }
      );
      this.map['a:ext'].render(xmlStream, model);
      this.map['a:off'].render(xmlStream, model);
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
        this.reset();
        this.model = {
          rot: parseInt(node.attributes['rot']) / 60000,
          rotation: (node.attributes.rot || 0) / 60000,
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
