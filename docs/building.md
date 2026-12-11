# Building from source

```
dotnet build OneDocument.slnx
dotnet test --solution OneDocument.slnx
build/ci.sh            # restore, build, test, samples, NativeAOT smoke, WebAssembly smoke, pack
```

The public surface of every library assembly is frozen in `src/<Project>/PublicAPI.Shipped.txt`, checked on each build by the public-API analyzer (build-only, nothing flows into the packages): a public type or member added, removed or changed without a listing edit fails the build. List an intended change in `PublicAPI.Unshipped.txt` (`tools/api/update-public-api.py --unshipped` does it); a release moves those lines into `Shipped`.

The .NET SDK version is pinned in `global.json`. Build output goes to `artifacts/` (ignored by git); set `ONEDOCUMENT_ARTIFACTS` to put it elsewhere.

## Repository layout

`src/` packages, `samples/` runnable examples, `tests/` unit tests, `tools/` harness and generator tools, `fuzz/` libFuzzer targets, `bench/` benchmarks, `smoke/` NativeAOT and WebAssembly smoke apps, `docs/` normative notes (index in [`docs/README.md`](README.md)).
