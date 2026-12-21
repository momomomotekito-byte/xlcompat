#!/usr/bin/env node
/**
 * xlcompat CLI。
 *
 *   xlcompat recalc <input> [--out <path>] [--locale <en-US|ja-JP>]
 *   xlcompat convert <input> <output>
 *   xlcompat eval "<formula>" [--file <path>] [--locale <en-US|ja-JP>]
 *   xlcompat functions
 *   xlcompat sheets <input>
 *   xlcompat cells <input> [--sheet <name>]
 *   xlcompat deps <input>
 *   xlcompat pivot <input> --row <col> --value <col> [--func sum] [--out <path>]
 *   xlcompat whatif <input> --formula <ref> --input <ref> --values "1,2,3"
 *   xlcompat encrypt <input> <output> --password <p>
 *   xlcompat decrypt <input> <output> --password <p>
 *   xlcompat sign <input> <output> --key <private.pem> --cert <cert.pem>
 *   xlcompat verify <input> --key <public.pem>
 *   xlcompat diff <a> <b>
 *   xlcompat styles <input> [--sheet <name>]
 *   xlcompat --help
 *
 * 外部パッケージは使わず、process.argv を自前で解析する。
 */
export {};
