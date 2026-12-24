import * as crypto from 'crypto';

export { escapeAttr, escapeHtml } from '../util/htmlEscape';

export function scriptJson(value: unknown): string {
    return JSON.stringify(value).replace(/</g, '\\u003c');
}

/** 128 random bits as hex: every value equally likely, unlike a byte taken modulo an alphabet. */
export function randomNonce(): string {
    return crypto.randomBytes(16).toString('hex');
}
