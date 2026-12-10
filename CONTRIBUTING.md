# Contributing

Thanks for helping. The project is small on purpose: one dependency (`fflate`), no network access.

```sh
npm install        # also builds dist/ through the "prepare" script
npm test           # vitest: unit tests and golden test vectors
npm run lint       # eslint + prettier --check
npm run typecheck
```

## Adding or changing a rule

1. Add the rule metadata (id, severity, WCAG criteria) to `src/catalog.ts`. The EN 301 549 clause is
   derived (`10.<criterion>`); check the clause exists in clause 10 of EN 301 549 V3.2.1.
2. Implement it in `src/rules/docx.ts` and/or `src/rules/pptx.ts`.
3. Add golden vectors to `scripts/gen-vectors.mjs`, run `node scripts/gen-vectors.mjs` and commit
   the JSON. Every rule needs at least one vector that triggers it and one near-miss that does not.
4. Cite the primary source (WCAG, EN 301 549, ECMA-376 / ISO 29500, Microsoft Open Specifications)
   in the pull request. Please do not add rules from memory: a wrong rule is worse than a missing one.

Prefer precision over recall: findings that need a human decision get severity `review`.
Commits: short imperative subject; no generated attribution trailers are needed.
