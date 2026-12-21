const {SaxesParser} = require('saxes');
const {bufferToString} = require('./browser-buffer-decode');

module.exports = async function* (iterable) {
  const saxesParser = new SaxesParser();
  let error;
  saxesParser.on('error', err => {
    error = err;
  });
  let events = [];
  saxesParser.on('opentag', value => events.push({eventType: 'opentag', value}));
  saxesParser.on('text', value => events.push({eventType: 'text', value}));
  saxesParser.on('closetag', value => events.push({eventType: 'closetag', value}));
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
