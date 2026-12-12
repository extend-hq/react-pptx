# Third-party notices

## Office parsing and chart rendering

The browser runtime bundles the PowerPoint parser, OpenDocument parser, shared
OfficeArt renderer, and chart renderer from [Duke Office](https://github.com/extend-hq/duke-office).
Their MIT license is included in the published package at
`THIRD_PARTY_LICENSES/extend-office.txt`.

The embedded font data is covered by the notices in `THIRD_PARTY_LICENSES/office-fonts.txt`.

The shared OfficeArt renderer includes preset geometry definitions from
[Apache POI](https://poi.apache.org/) under the Apache License 2.0.
The published package includes the upstream license, notice, and source revision
information at `THIRD_PARTY_LICENSES/apache-poi-LICENSE.txt`,
`THIRD_PARTY_LICENSES/apache-poi-NOTICE.txt`, and
`THIRD_PARTY_LICENSES/apache-poi-SOURCE.md`.

The chart renderer embeds its own map boundary data for Excel map charts; the
published package no longer ships TopoJSON atlases or JavaScript chart libraries.

## Virtualized scrolling

The continuous-scroll mode and React thumbnail rails are windowed with
[`@tanstack/virtual-core`](https://github.com/TanStack/virtual) and
[`@tanstack/react-virtual`](https://github.com/TanStack/virtual) (MIT License,
Copyright (c) 2021-present Tanner Linsley), bundled into the published
JavaScript so the package has no runtime dependencies beyond React. The MIT
license text is included at `THIRD_PARTY_LICENSES/MIT.txt`.

## Vanilla JavaScript renderer

The `@extend-ai/react-pptx/vanilla` entry bundles [Preact](https://preactjs.com/)
(MIT License, Copyright (c) 2015-present Jason Miller) so the viewer runs
without React. Its license is included in the published package at
`dist/preact-license.txt`.

## Agent SDK

The agent entry bundles fflate for ZIP updates and @xmldom/xmldom for XML editing in browsers and Node. Their license texts are included in `THIRD_PARTY_LICENSES/fflate.txt` and `THIRD_PARTY_LICENSES/xmldom.txt`.
