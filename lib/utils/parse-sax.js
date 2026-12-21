const {SaxesParser} = require('saxes');
const {bufferToString} = require('./browser-buffer-decode');

// Strip 'x:' prefix used by HAN CELL for spreadsheet tags (but preserve other prefixes like dc:, cp:, etc.)
function normalizeTagName(name) {
  return name.startsWith('x:') ? name.substring(2) : name;
}

module.exports = async function* (iterable, options = {}) {
  // VML drawings rely on 'x:'-prefixed tag names (x:ClientData, x:Locked, ...) and
  // opt out of the HAN CELL normalization via {stripXPrefix: false}.
  const stripXPrefix = options.stripXPrefix !== false;
  const normalize = name => (stripXPrefix ? normalizeTagName(name) : name);
  const saxesParser = new SaxesParser();
  let error;
  saxesParser.on('error', err => {
    error = err;
  });
  let events = [];
  saxesParser.on('opentag', value => {
    // Normalize 'x:' prefix for compatibility with HAN CELL
    const normalizedValue = {...value, name: normalize(value.name)};
    events.push({eventType: 'opentag', value: normalizedValue});
  });
  saxesParser.on('text', value => events.push({eventType: 'text', value}));
  saxesParser.on('closetag', value => {
    // Normalize 'x:' prefix for compatibility with HAN CELL
    const normalizedValue = {...value, name: normalize(value.name)};
    events.push({eventType: 'closetag', value: normalizedValue});
  });
  // Advance manually so closing the XML parser early does not destroy the input stream.
  const iterator = iterable[Symbol.asyncIterator]
    ? iterable[Symbol.asyncIterator]()
    : iterable[Symbol.iterator]();
  let frag;
  while (true) {
    const {done, value: chunk} = await iterator.next();
    if (done) {
      break;
    }
    const utf8Chunk = frag ? Buffer.concat([frag, chunk]) : chunk;
    const rv = bufferToString(utf8Chunk);
    saxesParser.write(rv.text);
    frag = rv.chunk;
    // saxesParser.write and saxesParser.on() are synchronous,
    // so we can only reach the below line once all events have been emitted
    if (error) throw error;
    // As a performance optimization, we gather all events instead of passing
    // them one by one, which would cause each event to go through the event queue
    yield events;
    events = [];
  }
};
