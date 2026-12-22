const BaseXform = require('../base-xform');

class BrkXform extends BaseXform {
  get tag() {
    return 'brk';
  }

  render(xmlStream, model) {
    xmlStream.leafNode('brk', model);
  }

  parseOpen(node) {
    if (node.name === this.tag) {
      this.model = {};
      ['id', 'max', 'min', 'man', 'pt'].forEach(name => {
        if (node.attributes[name] !== undefined) {
          this.model[name] = parseInt(node.attributes[name], 10);
        }
      });
      return true;
    }
    return false;
  }

  parseClose() {
    return false;
  }
}

module.exports = BrkXform;
