# KeyLens

KeyLens audits local Excel workbooks for mismatched and missed join pairs. It compares the row pairs produced by common pandas imports with pairs inferred from Excel display keys, then reports concrete examples and data-quality risks. Workbook contents are processed locally; KeyLens does not upload them.

**Current release:** `0.0.1` · **Python:** 3.10+ · **License:** all rights reserved (see [LICENSE](LICENSE)). Public visibility does not grant permission to copy, modify, or redistribute this software.

## Install

```bash
python -m pip install keylens==0.0.1
```

The package name and first PyPI release may not yet be available. If installation returns ‘No matching distribution’, use a published release artifact once available; no platform should be considered supported until its GitHub Actions wheel build and installation test pass.

Before the first PyPI publication, the owner must register the repository/workflow/environment as a PyPI Trusted Publisher; no upload has been performed.

## Quick start

```python
import keylens

report = keylens.audit("orders.xlsx", "products.xlsx", key="sku")
report.show()
print(report.summary)
print(report.issues)
```

`audit` reads local `.xlsx` files. It checks pandas-style joins against displayed Excel keys, distinguishing false matches from missed matches. Reports are available through `.show()`, `.summary`, `.issues`, `.to_dict()` and `.to_json()`. The library also provides baseline, all-pairs, and merged-result audit APIs.

## Composite keys and join modes

Pass a single header name or an **ordered tuple/list of header names** as `key`; for example `key=("region", "sku")`. Component order matters: `("region", "sku")` is a different key from `("sku", "region")`. Each participating workbook must use the same key-column names in that order.

`verify_merge(..., join=...)` supports `inner`, `left`, `right`, `outer`, `left_anti`, and `right_anti`. When verifying a merge of N source tables, source mapping insertion order is significant: `left` and `left_anti` use the first source as the left side; `right` and `right_anti` use the last source as the right side. `inner` requires the key in every source; `outer` accepts a key present in any source. The anti modes retain keys present only in the selected end source. Cross joins, arbitrary aggregation, and arbitrary filtering are not supported.

## Platform and build status

The comparison kernel is compiled from Blood 0.0.22 and bundled in the wheel. Linux x86_64/aarch64, macOS 15+ arm64/x86_64, and Windows x86_64 are intended build targets. Windows is experimental upstream and requires clang 16+, `lld-link`, MSVC, and the Windows SDK. Intel macOS is cross-compiled on Apple Silicon, then smoke-tested on an Intel runner. Linux wheels must target `manylinux_2_28` (glibc 2.27 baseline), not a generic Linux tag. **These are target plans, not a claim that binary artifacts currently pass:** publish platform support only after the matching Actions build and installed-wheel tests succeed.

Source builds need Blood 0.0.22 and a working native toolchain. `KEYLENS_BLOOD_TARGET` selects a Blood target and `KEYLENS_WHEEL_PLATFORM_TAG` may be set only by a platform-specific CI job that verifies the resulting binary’s actual compatibility.

## Privacy, security, and contributions

Reports can contain original workbook cell values. Treat output as sensitive and do not share it without authorization. Please report security issues privately to the repository owner; avoid including workbook data in public reports.

Issues and bug reports are welcome. Contributions, patches, and pull requests are **not licensed for reuse** by this notice; obtain written permission from copyright owner `qianorbit` before submitting material you expect to be copied, modified, or redistributed.

## References

- Blood compiler and releases: <https://github.com/anomalyco/blood>
- Blood target support: <https://github.com/anomalyco/blood/blob/dev/docs/targets.md>
- Blood Windows bootstrap: <https://github.com/anomalyco/blood/blob/dev/docs/windows-bootstrap.md>
- GitHub-hosted runner images: <https://docs.github.com/en/actions/reference/runners/github-hosted-runners>
- cibuildwheel platform guidance: <https://cibuildwheel.pypa.io/en/stable/platforms/>
- Python binary extension packaging: <https://packaging.python.org/en/latest/guides/packaging-binary-extensions/>
- PyPI Trusted Publishers: <https://packaging.python.org/en/latest/guides/publishing-package-distribution-releases-using-github-actions-ci-cd-workflows>
