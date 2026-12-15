# Schemas used by the harness (L13 `schema-valid`)

These files are copied byte for byte, not modified. At run time the harness
(`src/schema.ts`) copies them into its scratch folder, adds small wrapper schemas
that import `w3c/xml.xsd` before an Office schema, and corrects one published
error in that copy only: three attribute defaults in Strict `wml.xsd` say `"off"`
for `ST_OnOff`, which Strict defines as `xsd:boolean`, so libxml2 does not compile
the schema; the copy says `"false"`. Nothing here is edited.

## ECMA-376, 5th edition (ISO/IEC 29500)

Source: Ecma International, <https://ecma-international.org/publications-and-standards/standards/ecma-376/>.

| folder | from | archive | SHA-256 of the inner archive |
|---|---|---|---|
| `ecma-376/transitional/` | Part 4, Transitional Migration Features (December 2016): `ECMA-376-4_5th_edition_december_2016.zip` → `OfficeOpenXML-XMLSchema-Transitional.zip` | all 26 `.xsd` | `d34187520749998af306faf1b730e568b0ca6d88ad24638a407c0a9bb4ca04fc` |
| `ecma-376/strict/` | Part 1, Fundamentals and Markup Language Reference (December 2016): `ECMA-376-1_5th_edition_december_2016.zip` → `OfficeOpenXML-XMLSchema-Strict.zip` | all 21 `.xsd` | `73fab4b04ddd93da020ed07583f755466dcaf69f115b2ff6649af7ae16a816f7` |
| `ecma-376/opc/` | Part 2, Open Packaging Conventions (December 2021): `ECMA-376-2_5th_edition_december_2021.zip` → `OpenPackagingConventions-XMLSchema.zip` | `opc-contentTypes.xsd`, `opc-relationships.xsd` (core properties and digital signatures import Dublin Core schemas that are not included; they are not checked) | `e5a0a7c1f43ac8b8f66d850f48545c2ead09f6d632bb8539fab79962c7fd55df` |

Licence: Ecma's default copyright notice
(<https://ecma-international.org/policies/by-ipr/ecma-text-copyright-policy/>):

> COPYRIGHT NOTICE
> © Ecma International
> By obtaining and/or copying this work, you (the licensee) agree that you have read, understood, and will comply with the following terms and conditions.
> This document may be copied, published and distributed to others, and certain derivative works of it may be prepared, copied, published, and distributed, in whole or in part, provided that the above copyright notice and this Copyright License and Disclaimer are included on all such copies and derivative works. The only derivative works that are permissible under this Copyright License and Disclaimer are: (i) works which incorporate all or portion of this document for the purpose of providing commentary or explanation (such as an annotated version of the document), (ii) works which incorporate all or portion of this document for the purpose of incorporating features that provide accessibility, (iii) translations of this document into languages other than English and into different formats and (iv) works by making use of this specification in standard conformant products by implementing (e.g. by copy and paste wholly or partly) the functionality therein.
> However, the content of this document itself may not be modified in any way, including by removing the copyright notice or references to Ecma International, except as required to translate it into languages other than English or into a different format.
> The official version of an Ecma International document is the English language version on the Ecma International website. In the event of discrepancies between a translated version and the official version, the official version shall govern.
> The limited permissions granted above are perpetual and will not be revoked by Ecma International or its successors or assigns.
> This document and the information contained herein is provided on an "AS IS" basis and ECMA INTERNATIONAL DISCLAIMS ALL WARRANTIES, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO ANY WARRANTY THAT THE USE OF THE INFORMATION HEREIN WILL NOT INFRINGE ANY OWNERSHIP RIGHTS OR ANY IMPLIED WARRANTIES OF MERCHANTABILITY OR FITNESS FOR A PARTICULAR PURPOSE.

The schemas are copied unmodified and used to check conformance (use (iv)).

## W3C `xml.xsd`

`w3c/xml.xsd`: the schema for the `xml:` namespace (`xml:space`, `xml:lang`),
<https://www.w3.org/2001/xml.xsd>, © W3C, published under the W3C Software and
Document License (<https://www.w3.org/copyright/software-license/>), which permits
copying and redistribution with this notice. Copied unmodified.
