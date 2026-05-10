# @swarmai/meeting-xlsx-reader

> **SwarmAI Meeting Hub plugin** — Extracts text + per-sheet structure from spreadsheets shared in a Meeting Hub meeting.

Maintained by [NorthPeak Malaysia](https://github.com/northpeakmalaysia). Published to the [SwarmAI Hub](https://hub.northpeak.app) as an `official`-tier package.

## Install

From the SwarmAI Meeting Hub super-admin UI: **Plugins → Install `@swarmai/meeting-xlsx-reader`**. Or programmatically:

```http
POST /admin/hub/plugins/install
{ "id": "@swarmai/meeting-xlsx-reader" }
```

The Meeting Hub fetches the tarball from this repo's GitHub release, verifies its SHA-256 against the registered checksum, extracts to `<hub-data>/plugins/swarmai__meeting-xlsx-reader/`, and loads it on next boot.

## Build (for forks)

```sh
pnpm install
pnpm build
pnpm typecheck
```

## License

MIT.
