# Changesets

Every pull request that changes a published package adds a changeset:

```sh
pnpm changeset
```

Pick the packages, the bump and write one or two sentences for users. The six
public packages version together (see `fixed` in `config.json`), so a change to
any of them releases all six at the same version.

While the project is below `1.0`, a breaking change is a `minor` bump and
everything else is a `patch`.
