const guid = /^\{?[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}\}?$/i;

export const isGuid = (id) => guid.test(id);

export const shortId = (id) => (id.length < 10 ? id : `${id.slice(0, 4)}...${id.slice(-4)}`);

/** Names of directory objects by id. Ids are compared without regard to case. */
export class NameCache {
    #names = new Map();

    has(id) { return this.#names.has(id.toLowerCase()); }

    get(id) { return this.#names.get(id.toLowerCase()); }

    set(id, name) { this.#names.set(id.toLowerCase(), name); }

    /** The name to print: the known name, or else a shortened id. */
    label(id, prefix) {
        const name = this.get(id);
        if (name) { return name; }
        if (!isGuid(id)) { return id; }
        return prefix ? `${prefix} (${shortId(id)})` : shortId(id);
    }
}
