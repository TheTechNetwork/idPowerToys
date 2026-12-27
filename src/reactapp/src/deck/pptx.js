import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { notesMasterXml, notesSlideXml } from './notesXml';

// A .pptx file is a zip of XML parts. This module knows how those parts hang together, and nothing about policies.

const ns = {
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
    p14: 'http://schemas.microsoft.com/office/powerpoint/2010/main',
    r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
    types: 'http://schemas.openxmlformats.org/package/2006/content-types',
    app: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    dc: 'http://purl.org/dc/elements/1.1/',
    dcterms: 'http://purl.org/dc/terms/',
    cp: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
};
const contentType = (name) => `application/vnd.openxmlformats-officedocument.presentationml.${name}+xml`;

const parse = (xml) => new DOMParser().parseFromString(xml, 'application/xml');
const serialize = (doc) => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(doc.documentElement);

/** Leaves out the characters that XML can't hold. */
const clean = (text) => String(text ?? '').toWellFormed().replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '');

const element = (parent, prefix, name, attributes = {}) => {
    const node = parent.ownerDocument.createElementNS(ns[prefix], `${prefix}:${name}`);
    for (const [key, value] of Object.entries(attributes)) { node.setAttribute(key, value); }
    return node;
};
const append = (parent, prefix, name, attributes) => parent.appendChild(element(parent, prefix, name, attributes));

const relationshipsPath = (path) => path.replace(/([^/]+)$/, '_rels/$1.rels');

/** Adds a relationship to a .rels part and returns its id. */
const relate = (doc, type, target, mode) => {
    const node = doc.createElementNS(ns.rels, 'Relationship');
    const used = [...doc.documentElement.children].map((child) => Number(child.getAttribute('Id').replace(/\D/g, '')) || 0);
    const id = `rId${Math.max(0, ...used) + 1}`;
    node.setAttribute('Id', id);
    node.setAttribute('Type', type.includes(':') ? type : `${ns.r}/${type}`);
    node.setAttribute('Target', target);
    if (mode) { node.setAttribute('TargetMode', mode); }
    doc.documentElement.appendChild(node);
    return id;
};

export class Slide {
    #shapes = new Map();

    constructor(path, doc, relationships) {
        this.path = path;
        this.relationships = relationships;
        const tree = doc.getElementsByTagNameNS(ns.p, 'spTree')[0];
        for (const shape of tree.children) {
            const properties = shape.getElementsByTagNameNS(ns.p, 'cNvPr')[0];
            if (properties?.getAttribute('name')) { this.#shapes.set(properties.getAttribute('name'), { shape, properties }); }
        }
    }

    #find(name) {
        const found = this.#shapes.get(name);
        if (!found) { throw new Error(`The template has no shape called ${name}`); }
        return found;
    }

    /** Replaces the text and keeps the look of the first words. Without a text, the template's own text stays. */
    setText(name, text) {
        if (text === null || text === undefined) { return; }
        const [paragraph, ...otherParagraphs] = this.#paragraphs(name);
        const [run, ...otherRuns] = paragraph.getElementsByTagNameNS(ns.a, 'r');
        run.getElementsByTagNameNS(ns.a, 't')[0].textContent = clean(text).replace(/\s*[\r\n]+\s*/g, ' ');
        [...otherParagraphs, ...otherRuns].forEach((node) => node.remove());
    }

    /** Replaces the text with one paragraph for each line. Headings, the lines without a dash, can be bold. */
    setLines(name, text, { boldHeadings = true } = {}) {
        const paragraphs = this.#paragraphs(name);
        const body = paragraphs[0].parentNode;
        paragraphs.forEach((node) => node.remove());
        for (const line of clean(text).split(/\r\n|\r|\n/)) {
            const paragraph = append(body, 'a', 'p');
            const look = { lang: 'en-US', sz: '1100', ...(boldHeadings && line && !line.trim().startsWith('-') ? { b: '1' } : {}), dirty: '0' };
            if (line) {
                const run = append(paragraph, 'a', 'r');
                append(run, 'a', 'rPr', look);
                append(run, 'a', 't').textContent = line;
            } else {
                append(paragraph, 'a', 'endParaRPr', look);
            }
        }
    }

    #paragraphs(name) {
        const paragraphs = [...this.#find(name).shape.getElementsByTagNameNS(ns.a, 'p')];
        if (paragraphs.length === 0) { throw new Error(`The shape ${name} in the template has no text`); }
        return paragraphs;
    }

    /** Removes the shapes unless they are wanted. */
    show(wanted, ...names) {
        if (!wanted) { names.forEach((name) => this.#find(name).shape.remove()); }
    }

    setLink(name, url) {
        const { properties } = this.#find(name);
        const link = element(properties, 'a', 'hlinkClick');
        link.setAttributeNS(ns.r, 'r:id', relate(this.relationships, 'hyperlink', url, 'External'));
        properties.insertBefore(link, properties.firstChild);
    }
}

export class Presentation {
    #files;

    #parts = new Map();

    #presentation;

    #slideIds;

    #sections;

    #nextId;

    #slideCount;

    #hasNotes = false;

    constructor(bytes) {
        this.#files = unzipSync(bytes);
        this.#presentation = this.#part('ppt/presentation.xml');
        this.#slideIds = this.#presentation.getElementsByTagNameNS(ns.p, 'sldIdLst')[0];
        this.#sections = this.#presentation.getElementsByTagNameNS(ns.p14, 'sectionLst')[0];
        this.#nextId = Math.max(...[...this.#slideIds.children].map((node) => Number(node.getAttribute('id')))) + 1;
        this.#slideCount = this.#slideIds.children.length;
    }

    /** The XML of a part. Changes to it end up in the file. */
    #part(path) {
        if (!this.#parts.has(path)) { this.#parts.set(path, parse(strFromU8(this.#files[path]))); }
        return this.#parts.get(path);
    }

    #addType(path, type) {
        const types = this.#part('[Content_Types].xml');
        const node = types.createElementNS(ns.types, 'Override');
        node.setAttribute('PartName', `/${path}`);
        node.setAttribute('ContentType', type);
        types.documentElement.appendChild(node);
    }

    #slidePath(index) {
        const id = this.#slideIds.children[index].getAttributeNS(ns.r, 'id');
        const relationships = this.#part('ppt/_rels/presentation.xml.rels').documentElement.children;
        return `ppt/${[...relationships].find((node) => node.getAttribute('Id') === id).getAttribute('Target')}`;
    }

    slide(index) {
        const path = this.#slidePath(index);
        return new Slide(path, this.#part(path), this.#part(relationshipsPath(path)));
    }

    addSection(name) {
        const section = append(this.#sections, 'p14', 'section', { name, id: `{${crypto.randomUUID().toUpperCase()}}` });
        return append(section, 'p14', 'sldIdLst');
    }

    /** Adds a copy of a slide at the end of the deck, in the given section. */
    copySlide(index, section) {
        const source = this.#slidePath(index);
        const path = `ppt/slides/slide${++this.#slideCount}.xml`;
        const doc = this.#part(source).cloneNode(true);
        const relationships = this.#part(relationshipsPath(source)).cloneNode(true);
        const creationId = doc.getElementsByTagNameNS(ns.p14, 'creationId')[0];
        creationId?.setAttribute('val', String(crypto.getRandomValues(new Uint32Array(1))[0]));

        this.#parts.set(path, doc);
        this.#parts.set(relationshipsPath(path), relationships);
        this.#addType(path, contentType('slide'));

        const id = String(this.#nextId++);
        const entry = append(this.#slideIds, 'p', 'sldId', { id });
        entry.setAttributeNS(ns.r, 'r:id', relate(this.#part('ppt/_rels/presentation.xml.rels'), 'slide', path.slice('ppt/'.length)));
        append(section, 'p14', 'sldId', { id });

        return new Slide(path, doc, relationships);
    }

    addNotes(slide, text) {
        this.#addNotesMaster();
        const name = slide.path.replace(/.*\/slide/, 'notesSlide');
        const path = `ppt/notesSlides/${name}`;
        this.#parts.set(path, parse(notesSlideXml));
        this.#addType(path, contentType('notesSlide'));

        const relationships = parse(`<Relationships xmlns="${ns.rels}"/>`);
        relate(relationships, 'notesMaster', '../notesMasters/notesMaster1.xml');
        relate(relationships, 'slide', `../slides/${slide.path.replace(/.*\//, '')}`);
        this.#parts.set(relationshipsPath(path), relationships);
        relate(slide.relationships, 'notesSlide', `../notesSlides/${name}`);

        const body = this.#parts.get(path).getElementsByTagNameNS(ns.p, 'txBody')[0];
        for (const line of clean(text).split(/\r\n|\r|\n/)) {
            const paragraph = append(body, 'a', 'p');
            if (line) {
                const run = append(paragraph, 'a', 'r');
                append(run, 'a', 'rPr', { lang: 'en-US', dirty: '0' });
                append(run, 'a', 't').textContent = line;
            }
        }
    }

    /** Slides can only have notes when the deck has a notes master, which needs a theme of its own. */
    #addNotesMaster() {
        if (this.#hasNotes) { return; }
        this.#hasNotes = true;
        const master = 'ppt/notesMasters/notesMaster1.xml';
        const theme = 'ppt/theme/theme2.xml';
        this.#parts.set(master, parse(notesMasterXml));
        this.#addType(master, contentType('notesMaster'));
        this.#files[theme] = this.#files['ppt/theme/theme1.xml'];
        this.#addType(theme, 'application/vnd.openxmlformats-officedocument.theme+xml');

        const relationships = parse(`<Relationships xmlns="${ns.rels}"/>`);
        relate(relationships, 'theme', '../theme/theme2.xml');
        this.#parts.set(relationshipsPath(master), relationships);

        const list = element(this.#presentation.documentElement, 'p', 'notesMasterIdLst');
        this.#presentation.documentElement.insertBefore(list, this.#slideIds);
        append(list, 'p', 'notesMasterId')
            .setAttributeNS(ns.r, 'r:id', relate(this.#part('ppt/_rels/presentation.xml.rels'), 'notesMaster', 'notesMasters/notesMaster1.xml'));
    }

    removeSlide(index) {
        const path = this.#slidePath(index);
        const entry = this.#slideIds.children[index];
        const id = entry.getAttribute('id');
        const relationshipId = entry.getAttributeNS(ns.r, 'id');
        entry.remove();
        [...this.#sections.getElementsByTagNameNS(ns.p14, 'sldId')].filter((node) => node.getAttribute('id') === id).forEach((node) => node.remove());
        this.#removeRelationship('ppt/_rels/presentation.xml.rels', (node) => node.getAttribute('Id') === relationshipId);
        this.#removePart(path);
        this.#removePart(relationshipsPath(path));
    }

    #removeRelationship(path, matches) {
        [...this.#part(path).documentElement.children].filter(matches).forEach((node) => node.remove());
    }

    #removePart(path) {
        this.#parts.delete(path);
        delete this.#files[path];
        const types = this.#part('[Content_Types].xml').documentElement;
        [...types.children].filter((node) => node.getAttribute('PartName') === `/${path}`).forEach((node) => node.remove());
    }

    /** Replaces the template's own author, dates, slide count and sensitivity label. */
    setProperties({ author, date }) {
        const core = this.#part('docProps/core.xml');
        const set = (space, name, value) => {
            const node = core.getElementsByTagNameNS(ns[space], name)[0];
            if (node) { node.textContent = value; }
        };
        const time = `${date.toISOString().slice(0, 19)}Z`;
        set('dc', 'creator', clean(author));
        set('cp', 'lastModifiedBy', clean(author));
        set('cp', 'revision', '1');
        set('dcterms', 'created', time);
        set('dcterms', 'modified', time);

        const app = this.#part('docProps/app.xml');
        const slides = String(this.#slideIds.children.length);
        const properties = [...app.documentElement.children];
        properties.filter(({ localName }) => ['Slides', 'Notes'].includes(localName)).forEach((node) => { node.textContent = slides; });
        properties.filter(({ localName }) => ['TotalTime', 'Words', 'Paragraphs', 'HeadingPairs', 'TitlesOfParts'].includes(localName))
            .forEach((node) => node.remove());

        const label = 'docMetadata/LabelInfo.xml';
        if (this.#files[label]) {
            this.#removePart(label);
            this.#removeRelationship('_rels/.rels', (node) => node.getAttribute('Target') === label);
        }
    }

    save() {
        const files = { ...this.#files };
        for (const [path, doc] of this.#parts) { files[path] = strToU8(serialize(doc)); }
        // The content types come first, as in the files PowerPoint writes. The pictures are compressed already.
        const { '[Content_Types].xml': types, ...others } = files;
        const entries = Object.entries(others).map(([path, bytes]) => [path, /\.(png|jpe?g)$/.test(path) ? [bytes, { level: 0 }] : bytes]);
        return zipSync({ '[Content_Types].xml': types, ...Object.fromEntries(entries) });
    }
}
