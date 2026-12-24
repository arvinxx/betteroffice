# Unofficial packages

Builds the PPT engine of this fork into npm packages. Not published or endorsed by the BetterOffice / OpenOOXML project.

| Package | Takes the place of |
| --- | --- |
| `@arvinxx/better-office` | `@betteroffice/pptx` (wasm: browser and Node.js) |
| `@arvinxx/better-office-react` | `@betteroffice/pptx-react` |
| `@arvinxx/better-office-native` | `@betteroffice/pptx-native` (Node.js) |
| `@arvinxx/better-office-native-<platform>` | its binary, installed along with it |

Platforms: `linux-x64-gnu`, `linux-arm64-gnu`, `darwin-arm64`.

`.github/workflows/arvinxx-packages.yml` builds and checks all of them on every push to `release/arvinxx-*`. To release: set `version.txt`, push, then push the tag `arvinxx-v<version>`.
