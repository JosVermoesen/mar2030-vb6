# Telebib2 JSON Schema Registry

This repository is the **single source of truth** for the Telebib2 JSON Schema
standard. Its published content is distributed as static, dereferenceable files
at **`https://json.telebib2.org`**, where every schema `$id` resolves.

Telebib2 is the Belgian insurance data-exchange standard. This registry hosts its
JSON Schema representation (migrated from EDIFACT).

---

## Consuming the schemas

Each schema is addressable by its `$id`, which resolves directly to the file on
the distribution sub-domain. For example:

```
https://json.telebib2.org/schemas/contract/contractEvent/M0103.202701.json
```

- Schemas are served as **static files** — this is a distribution endpoint, not
  a query API.
- Files are served with media type **`application/schema+json`** and with
  **CORS enabled** (read-only), so standard JSON Schema validators can
  dereference and load them across origins.
- Schemas target **JSON Schema draft 2020-12**.

> The registry publishes files only. Directory listing is disabled; discover
> available schemas through the catalog (when published) or the on-site browser
> at `https://www.telebib2.org`.

---

## Naming and versioning

- Message schemas are named `<MIG>.<YYYYNN>.json` — for example
  `M0103.202701.json`, where `202701` is the **release**.
- Shared components, lists, types and primitives are versioned by release year.
- A **release** groups the schemas valid for a given period of the annual cycle.

### Immutability

**A published release is immutable.** Once a version is published, its files are
never modified. Evolutions are delivered as **new versions**, never by rewriting
an existing one. Any change that breaks compatibility results in a new version
and is announced explicitly — never silently.

---

## Repository structure

```
schemas/       JSON Schema definitions, organised by functional domain
payloads/      Example payloads for reference
validation/    Validation artefacts
CHANGELOG.md   Human-readable summary of notable changes per release
```

The internal organisation of `schemas/` follows the Telebib2 architecture
(domains such as `contract/`, `claim/`, `financial-exchange/`, plus `shared/`,
`list/`, `type/`, `primitive/`).

---

## Custom dialect note

The standard uses a custom annotation keyword, **`description_i18n`**, carrying
`fr`/`nl` labels for bilingual (FR/NL) descriptions. Under draft 2020-12 an
unknown keyword is ignored by validators, so it does not affect validation. If a
formal `$vocabulary` dialect is adopted, its meta-schema will also be published
in this registry.

---

## Governance and maintainer documentation

The registry is maintained by the Telebib2 Normalisation Group. Maintainer-facing
documentation (workstation setup, SSH access, commit conventions, contribution
rules) is kept in the restricted maintainers' workspace on SharePoint, not in
this public repository.

For questions about the registry structure, naming or release cycle, contact the
Normalisation Group.

---

## License

> **To be defined.** The reuse and redistribution terms of the published schemas
> are pending a decision by the Normalisation Group. Until a `LICENSE` file is
> added, no explicit reuse grant is stated here.
