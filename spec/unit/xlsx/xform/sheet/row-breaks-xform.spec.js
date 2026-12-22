const testXformHelper = require('../test-xform-helper');

const RowBreaksXform = verquire('xlsx/xform/sheet/row-breaks-xform');

const expectations = [
  {
    title: 'rowBreaks',
    create() {
      return new RowBreaksXform();
    },
    initialModel: [
      {id: 2, max: 2, min: 0, man: 1},
      {id: 5, max: 2, min: 0, man: 1},
    ],
    preparedModel: [
      {id: 2, max: 2, min: 0, man: 1},
      {id: 5, max: 2, min: 0, man: 1},
    ],
    xml: '<rowBreaks count="2" manualBreakCount="2"><brk id="2" max="2" min="0" man="1"/><brk id="5" max="2" min="0" man="1"/></rowBreaks>',
    parsedModel: [
      {id: 2, max: 2, min: 0, man: 1},
      {id: 5, max: 2, min: 0, man: 1},
    ],
    tests: ['render', 'parse'],
  },
  {
    title: 'colBreaks',
    create() {
      return new RowBreaksXform('colBreaks');
    },
    initialModel: [
      {id: 3, max: 1048575, min: 0, man: 1},
      {id: 7, max: 1048575, min: 0, man: 0},
    ],
    preparedModel: [
      {id: 3, max: 1048575, min: 0, man: 1},
      {id: 7, max: 1048575, min: 0, man: 0},
    ],
    // manualBreakCount counts only breaks flagged man="1"
    xml: '<colBreaks count="2" manualBreakCount="1"><brk id="3" max="1048575" min="0" man="1"/><brk id="7" max="1048575" min="0" man="0"/></colBreaks>',
    parsedModel: [
      {id: 3, max: 1048575, min: 0, man: 1},
      {id: 7, max: 1048575, min: 0, man: 0},
    ],
    tests: ['render', 'parse'],
  },
  {
    title: 'colBreaks with pivot-table break flag',
    create() {
      return new RowBreaksXform('colBreaks');
    },
    initialModel: [{id: 1, max: 1048575, min: 0, man: 1, pt: 1}],
    preparedModel: [{id: 1, max: 1048575, min: 0, man: 1, pt: 1}],
    xml: '<colBreaks count="1" manualBreakCount="1"><brk id="1" max="1048575" min="0" man="1" pt="1"/></colBreaks>',
    parsedModel: [{id: 1, max: 1048575, min: 0, man: 1, pt: 1}],
    tests: ['render', 'parse'],
  },
];

describe('RowBreaksXform', () => {
  testXformHelper(expectations);
});
