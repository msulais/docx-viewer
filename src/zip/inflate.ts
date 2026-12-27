/**
 * Decompresses a raw DEFLATE (RFC 1951) byte stream using the native
 * Web Streams `DecompressionStream` API.
 */
export async function inflateRaw(compressed: Uint8Array): Promise<Uint8Array> {
	if (compressed.byteLength === 0) {
		return new Uint8Array(0)
	}

	const stream = new Blob([compressed as BlobPart])
		.stream()
		.pipeThrough(new DecompressionStream('deflate-raw'))

	const buffer = await new Response(stream).arrayBuffer()
	return new Uint8Array(buffer)
}

/**
 * Compresses bytes into a raw DEFLATE (RFC 1951) stream using the native
 * Web Streams `CompressionStream` API.
 */
export async function deflateRaw(input: Uint8Array): Promise<Uint8Array> {
	if (input.byteLength === 0) {
		return new Uint8Array(0)
	}

	const stream = new Blob([input as BlobPart])
		.stream()
		.pipeThrough(new CompressionStream('deflate-raw'))

	const buffer = await new Response(stream).arrayBuffer()
	return new Uint8Array(buffer)
}
