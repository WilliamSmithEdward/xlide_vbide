// Engine entry point. Serves one named pipe until the add-in disconnects or asks it to stop.

import net from 'node:net';
import { StringDecoder } from 'node:string_decoder';
import { Dispatcher, RpcError } from './dispatcher';
import { ErrorCode, type JsonRpcRequest, type JsonRpcResponse } from './protocol';

function pipePathFrom(argv: readonly string[]): string {
    const index = argv.indexOf('--pipe');
    const name = index >= 0 ? argv[index + 1] : undefined;

    if (!name) {
        throw new Error('Usage: xlide-engine --pipe <name>');
    }

    // Accept either a bare name or a full path, so a caller that already knows the convention and
    // one that does not both work.
    return name.startsWith('\\\\') ? name : `\\\\.\\pipe\\${name}`;
}

function respond(socket: net.Socket, response: JsonRpcResponse): void {
    if (!socket.destroyed && socket.writable) {
        try {
            socket.write(`${JSON.stringify(response)}\n`);
        } catch {
            // Socket closed between writable check and write.
        }
    }
}

function serve(socket: net.Socket, onShutdown: () => void): void {
    const dispatcher = new Dispatcher();

    socket.setNoDelay(true);

    // A StringDecoder rather than chunk.toString('utf8'), because a socket splits its chunks on
    // byte boundaries and a multi-byte character straddling two of them decodes to U+FFFD in
    // each half: the character is destroyed, silently, and only for large payloads. Module
    // source is exactly the large payload here.
    //
    // Latent under the current client: the shim serialises with System.Text.Json, whose default
    // encoder escapes every non-ASCII character to a \uXXXX sequence, so the bytes arriving are
    // ASCII and nothing can straddle. Verified by round-tripping a 35KB module of accented text
    // through the pipe intact (2026-08-07). Fixed anyway: the correctness of this loop should
    // not rest on an escaping default in another language on the far side of the pipe.
    const decoder = new StringDecoder('utf8');
    let pending: string[] = [];
    let inFlight = 0;
    let disconnected = false;
    let shutdownDone = false;

    const maybeFinishShutdown = (): void => {
        if (!shutdownDone && (dispatcher.shuttingDown || disconnected) && inFlight === 0) {
            shutdownDone = true;
            if (!socket.destroyed) {
                socket.end();
                socket.unref();
            }
            onShutdown();
        }
    };

    socket.on('data', (chunk) => {
        const text = decoder.write(chunk);
        if (text.length === 0) {
            return;
        }

        // Accumulate chunks that carry no newline in an array instead of growing a single string
        // and re-scanning from 0 on every chunk, avoiding O(N^2) copies on large payloads.
        if (!text.includes('\n')) {
            pending.push(text);
            return;
        }

        const joined = pending.length > 0 ? pending.join('') + text : text;
        pending = [];

        // One message per line. Advance a cursor and keep any trailing fragment for the next chunk.
        let start = 0;
        let newline = joined.indexOf('\n', start);
        while (newline >= 0) {
            const line = joined.slice(start, newline).trim();
            start = newline + 1;
            newline = joined.indexOf('\n', start);

            if (line.length > 0) {
                const tracked = handleLine(socket, dispatcher, line, () => {
                    inFlight -= 1;
                    maybeFinishShutdown();
                });
                if (tracked) {
                    inFlight += 1;
                }
            }
        }
        if (start < joined.length) {
            pending.push(joined.slice(start));
        }

        maybeFinishShutdown();
    });

    socket.on('close', () => {
        disconnected = true;
        maybeFinishShutdown();
    });

    socket.on('error', () => {
        // A client that disappears is an ordinary end of session, not a fault.
        socket.destroy();
    });
}

function handleLine(
    socket: net.Socket,
    dispatcher: Dispatcher,
    line: string,
    onAsyncSettled: () => void,
): boolean {
    let parsed: unknown;

    try {
        parsed = JSON.parse(line);
    } catch {
        respond(socket, {
            jsonrpc: '2.0',
            id: 0,
            error: { code: ErrorCode.ParseError, message: 'The message was not valid JSON.' },
        });
        return false;
    }

    if (parsed === null || typeof parsed !== 'object' || Array.isArray(parsed)) {
        respond(socket, {
            jsonrpc: '2.0',
            id: 0,
            error: {
                code: ErrorCode.InvalidRequest,
                message: 'The message must be a JSON object.',
            },
        });
        return false;
    }

    const request = parsed as JsonRpcRequest;

    if (typeof request.method !== 'string') {
        if (request.id !== undefined) {
            respond(socket, {
                jsonrpc: '2.0',
                id: request.id,
                error: { code: ErrorCode.InvalidRequest, message: 'The message named no method.' },
            });
        }
        return false;
    }

    // One shape for a failure, whether it was thrown or rejected.
    const fail = (error: unknown): void => {
        if (request.id === undefined) {
            return;
        }

        respond(socket, {
            jsonrpc: '2.0',
            id: request.id,
            error:
                error instanceof RpcError
                    ? error.toJson()
                    : {
                          code: ErrorCode.InternalError,
                          message: error instanceof Error ? error.message : String(error),
                      },
        });
    };

    try {
        const result = dispatcher.handle(request.method, request.params);

        // AN ANSWER THAT IS NOT READY YET.
        //
        // Checked BEFORE the notification early return so an async notification without an id
        // still tracks in-flight completion and cannot crash Node with UnhandledPromiseRejection.
        if (typeof (result as PromiseLike<unknown> | undefined)?.then === 'function') {
            const id = request.id;
            void Promise.resolve(result)
                .then((settled) => {
                    if (id !== undefined) {
                        respond(socket, { jsonrpc: '2.0', id, result: settled });
                    }
                }, fail)
                .catch(() => {
                    // Keep socket write or response errors from becoming unhandled rejections.
                })
                .finally(onAsyncSettled);
            return true;
        }

        // A message with no id is a notification and is deliberately not answered.
        if (request.id === undefined) {
            return false;
        }

        respond(socket, { jsonrpc: '2.0', id: request.id, result });
        return false;
    } catch (error) {
        fail(error);
        return false;
    }
}

function main(): void {
    const path = pipePathFrom(process.argv);

    const server = net.createServer((socket) => {
        serve(socket, () => {
            server.close();
            // Any other connection keeps the process alive; unref lets it exit once idle.
            server.unref();
        });
    });

    server.on('error', (error) => {
        process.stderr.write(`engine: ${error.message}\n`);
        process.exit(1);
    });

    server.listen(path, () => {
        // The add-in waits for this line before connecting, so the pipe is guaranteed to exist by
        // the time it dials.
        process.stdout.write(`listening ${path}\n`);
    });
}

main();
