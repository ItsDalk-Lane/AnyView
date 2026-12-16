// Types for the delivery check, so that a test can call it on a delivery of its own making.
export type DeliveredFile = { path: string; bytes: number; sha256: string };

export type Delivery = {
	/** What is wrong with the delivery; empty when it stands on its own. */
	problems: string[];
	/** Every file delivered, by its path from the plugin's directory, with its size and its digest. */
	files: DeliveredFile[];
	/** The digest of every file's path and digest together: changed by one byte, one file or one name anywhere. */
	whole: string;
	/** The size of every file together. */
	size: number;
};

export type DeliveryOptions = {
	/** What may stand beside the plugin in its directory — a file's or a directory's name — and is neither missed nor digested. */
	extra?: readonly string[];
};

export function checkDelivery(target: string, options?: DeliveryOptions): Promise<Delivery>;

/** What a release pack lays beside the plugin: the notices, and the licence files they name. */
export const RELEASE_NOTICES: readonly string[];
