import { strFromU8, unzipSync } from 'fflate';

const all = (node, name) => [...node.getElementsByTagNameNS('*', name)];
const paragraphs = (node) => all(node, 'p')
    .filter((p) => p.namespaceURI.endsWith('/drawingml/2006/main'))
    .map((p) => all(p, 't').map((t) => t.textContent).join(''));

/** Reads back what a person sees in a deck: the slides by section, with their shapes, texts, links and notes. */
export const readDeck = (bytes) => {
    const files = unzipSync(bytes);
    const parse = (path) => new DOMParser().parseFromString(strFromU8(files[path]).replace(/^\ufeff/, ''), 'application/xml');
    const relationships = (path) => Object.fromEntries(all(parse(path.replace(/([^/]+)$/, '_rels/$1.rels')), 'Relationship')
        .map((node) => [node.getAttribute('Id'), { type: node.getAttribute('Type').split('/').pop(), target: node.getAttribute('Target') }]));

    const presentation = parse('ppt/presentation.xml');
    const targets = relationships('ppt/presentation.xml');
    const sections = {};
    for (const section of all(presentation, 'section')) {
        for (const node of all(section, 'sldId')) { sections[node.getAttribute('id')] = section.getAttribute('name'); }
    }

    return all(all(presentation, 'sldIdLst')[0], 'sldId').map((entry) => {
        const id = [...entry.attributes].find(({ name }) => name !== 'id').value;
        const path = `ppt/${targets[id].target.replace(/^\/?ppt\//, '')}`;
        const links = relationships(path);
        const slide = { section: sections[entry.getAttribute('id')], shapes: [], texts: {} };
        for (const shape of [...all(parse(path), 'spTree')[0].children]) {
            const properties = all(shape, 'cNvPr')[0];
            const name = properties?.getAttribute('name');
            if (!name) { continue; }
            slide.shapes.push(name);
            const text = paragraphs(shape).join('\n').trimEnd();
            if (text) { slide.texts[name] = text; }
            const link = [...properties.children].find(({ localName }) => localName === 'hlinkClick');
            if (link) { slide.link = links[[...link.attributes].find(({ localName }) => localName === 'id').value].target.trim(); }
        }
        const notes = Object.values(links).find(({ type }) => type === 'notesSlide');
        if (notes) {
            const doc = parse(`ppt/notesSlides/${notes.target.split('/').pop()}`);
            const body = all(doc, 'sp').find((shape) => all(shape, 'ph')[0].getAttribute('type') === 'body');
            slide.notes = paragraphs(body).join('\n').trim();
        }
        return slide;
    });
};
