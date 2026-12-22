const XmlStream = require('../../../../utils/xml-stream');
const parseSax = require('../../../../utils/parse-sax');
const VmlShapeXform = require('./vml-shap-xform');
const FormCheckbox = require('../../../../doc/form-checkbox');
const BaseXform = require('../../base-xform');

class VmlDrawingXform extends BaseXform {
  constructor() {
    super();
    this.map = {
      'v:shape': new VmlShapeXform(),
    };
  }

  // VML drawings use 'x:'-prefixed tag names (x:ClientData, x:Locked, x:LockText, ...)
  // that the VML xforms match against, so keep them intact instead of applying the
  // HAN CELL 'x:' prefix normalization from parse-sax.
  async parseStream(stream) {
    return this.parse(parseSax(stream, {stripXPrefix: false}));
  }

  get tag() {
    return 'xml';
  }

  render(xmlStream, model) {
    const hasNotes =
      (model.comments && model.comments.length > 0) ||
      (model.hfImages && model.hfImages.length > 0);
    const hasFormControls = model.formControls && model.formControls.length > 0;

    xmlStream.openXml(XmlStream.StdDocAttributes);
    xmlStream.openNode(this.tag, VmlDrawingXform.DRAWING_ATTRIBUTES);

    xmlStream.openNode('o:shapelayout', {'v:ext': 'edit'});
    // Excel allocates VML shape ids workbook-globally in blocks of 1024 per drawing part and
    // expects each part to reserve a distinct block (ISO 29500 §14.2.2.14 "idmap"). Emitting
    // block "1" and shape ids _x0000_s1025... for every sheet makes Excel report workbooks with
    // comments on two or more sheets as corrupt. Use the sheet id as block index (sheet 1 ->
    // data="1", ids 1025+; sheet 2 -> data="2", ids 2049+; ...). Models without an id (e.g.
    // header/footer image drawings) keep block 1, as before. See exceljs/exceljs#3070.
    xmlStream.leafNode('o:idmap', {'v:ext': 'edit', data: model.id || 1});
    xmlStream.closeNode();

    // Shapetype 202 for notes/comments and header/footer images
    if (hasNotes) {
      xmlStream.openNode('v:shapetype', {
        id: '_x0000_t202',
        coordsize: '21600,21600',
        'o:spt': 202,
        path: 'm,l,21600r21600,l21600,xe',
      });
      xmlStream.leafNode('v:stroke', {joinstyle: 'miter'});
      xmlStream.leafNode('v:path', {
        gradientshapeok: 't',
        'o:connecttype': 'rect',
      });
      xmlStream.closeNode();
    }

    // Shapetype 201 for form control checkboxes
    if (hasFormControls) {
      xmlStream.openNode('v:shapetype', {
        id: '_x0000_t201',
        coordsize: '21600,21600',
        'o:spt': '201',
        path: 'm,l,21600r21600,l21600,xe',
      });
      xmlStream.leafNode('v:stroke', {joinstyle: 'miter'});
      xmlStream.leafNode('v:path', {
        shadowok: 'f',
        'o:extrusionok': 'f',
        strokeok: 'f',
        fillok: 'f',
        'o:connecttype': 'rect',
      });
      xmlStream.leafNode('o:lock', {'v:ext': 'edit', shapetype: 't'});
      xmlStream.closeNode();
    }

    if (hasNotes) {
      [...(model.comments || []), ...(model.hfImages || [])].forEach((item, index) => {
        // Offset shape ids into this sheet's 1024-id block so they are unique workbook-wide.
        this.map['v:shape'].render(xmlStream, item, ((model.id || 1) - 1) * 1024 + index);
      });
    }

    if (hasFormControls) {
      model.formControls.forEach(control => {
        this._renderCheckboxShape(xmlStream, control);
      });
    }

    xmlStream.closeNode();
  }

  /**
   * Render a checkbox form control shape
   */
  _renderCheckboxShape(xmlStream, control) {
    const shapeAttrs = {
      id: `_x0000_s${control.shapeId}`,
      type: '#_x0000_t201',
      style: FormCheckbox.getVmlStyle(control),
      'o:insetmode': 'auto',
      fillcolor: 'buttonFace [67]',
      strokecolor: 'windowText [64]',
      'o:preferrelative': 't',
      filled: 'f',
      stroked: 'f',
    };

    xmlStream.openNode('v:shape', shapeAttrs);

    // Fill element
    xmlStream.leafNode('v:fill', {'o:detectmouseclick': 't'});

    // Lock element
    xmlStream.leafNode('o:lock', {'v:ext': 'edit', text: 't'});

    // Textbox for label
    if (control.text) {
      xmlStream.openNode('v:textbox', {
        style: 'mso-direction-alt:auto',
        'o:singleclick': 't',
      });
      xmlStream.openNode('div', {style: 'text-align:left'});
      xmlStream.openNode('font', {face: 'Tahoma', size: '160', color: 'auto'});
      xmlStream.writeText(control.text);
      xmlStream.closeNode(); // font
      xmlStream.closeNode(); // div
      xmlStream.closeNode(); // v:textbox
    }

    // ClientData - the core of the checkbox control
    xmlStream.openNode('x:ClientData', {ObjectType: 'Checkbox'});

    // Anchor position
    xmlStream.openNode('x:Anchor');
    xmlStream.writeText(FormCheckbox.getVmlAnchor(control));
    xmlStream.closeNode();

    // Print settings
    xmlStream.leafNode('x:PrintObject', undefined, control.print ? 'True' : 'False');
    xmlStream.leafNode('x:AutoFill', undefined, 'False');
    xmlStream.leafNode('x:AutoLine', undefined, 'False');
    xmlStream.leafNode('x:TextVAlign', undefined, 'Center');

    // Linked cell
    if (control.link) {
      xmlStream.leafNode('x:FmlaLink', undefined, control.link);
    }

    // 3D appearance
    if (control.noThreeD) {
      xmlStream.leafNode('x:NoThreeD');
    }

    // Checked state (0 = unchecked, 1 = checked, 2 = mixed)
    xmlStream.leafNode('x:Checked', undefined, String(FormCheckbox.getVmlCheckedValue(control)));

    xmlStream.closeNode(); // x:ClientData
    xmlStream.closeNode(); // v:shape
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
          comments: [],
          hfImages: [],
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

  parseText(text) {
    if (this.parser) {
      this.parser.parseText(text);
    }
  }

  parseClose(name) {
    if (this.parser) {
      if (!this.parser.parseClose(name)) {
        if (this.parser.model.type === 'hfimage') {
          this.model.hfImages.push(this.parser.model);
        } else {
          this.model.comments.push(this.parser.model);
        }
        this.parser = undefined;
      }
      return true;
    }
    switch (name) {
      case this.tag:
        return false;
      default:
        // could be some unrecognised tags
        return true;
    }
  }

  reconcile(model, options) {
    model.hfImages.forEach(hfImage => {
      this.map['v:shape'].reconcile(hfImage, options);
    });
  }
}

VmlDrawingXform.DRAWING_ATTRIBUTES = {
  'xmlns:oa': 'urn:schemas-microsoft-com:office:activation',
  'xmlns:p': 'urn:schemas-microsoft-com:office:powerpoint',
  'xmlns:x': 'urn:schemas-microsoft-com:office:excel',
  'xmlns:o': 'urn:schemas-microsoft-com:office:office',
  'xmlns:v': 'urn:schemas-microsoft-com:vml',
};

module.exports = VmlDrawingXform;
