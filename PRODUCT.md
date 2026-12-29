# Product

<!-- impeccable:product-schema 1 -->

## Platform

web

## Users

- **Primary: procurement pharmacists** of the pharmacy department. They issue quotes (W / WM / WC) and purchase memos (ภย. / ขย. / ย. and the ว versions) at a desk during the working day, often several cases in a row, for real purchases.
- **Inventory staff** who take over after delivery: inspection memos (รย. / รยว.), the creditor report, and e-GP / GFMIS numbers. Some share a computer.
- They know the document names, hospital codes and HIS file names by heart. They do not know how the program stores data.

## Product Purpose

Turns the hospital's HIS exports into the whole chain of procurement documents, from quote to creditor report, and into purchasing and stock statistics.

Success means (confirmed by the developer, 29 Dec 2026):
1. Documents take less time than by hand.
2. Work passes from one person to the next without anyone having to ask where a case stands.

## Positioning

Made only for the pharmacy department of Rajavithi Hospital 2 (Rangsit). Its document formats, number books and order of work are that department's own, so its abbreviations are used as they are. No plan to serve other hospitals.

## Operating Context

- Order of work: quote (W) → ภย. → ขย. / ย. → e-GP steps 1–4 → delivery received in HIS → รย. → remaining e-GP / GFMIS numbers → creditor report (ภ-).
- WB is a drug-loan quote, outside this chain.
- Users drag Excel exports from HIS onto the page. HIS files stay on that computer. Quotes, memo values, รย. records, people and number books are shared between connected computers.
- So two computers can show different deliveries while showing the same document numbers. The interface has to explain this when it happens.
- Output is Word and Excel, printed and signed on paper.

## Capabilities and Constraints

- One self-contained page (`index.html`, ES5-style JavaScript), served by GitHub Pages. Everything runs in the browser.
- Shared store: a Google Sheet through Apps Script. Offline means read only: no new numbers.
- Document formats follow the department's samples; a format change needs the users' confirmation.
- Real hospital data, staff names and the signature template never enter the public repository.
- Real use is under way: `master` is the live page, new features wait on the version branch.

## Brand Commitments

- Name: ระบบจัดซื้อยาและเวชภัณฑ์ โรงพยาบาลราชวิถี 2 (รังสิต), with the hospital logo `logo-rj2.jpg`.
- Corner icon `icon-inventory.png` is used as supplied, never redrawn, with its Flaticon credit visible.
- The credit block and copyright notice stay intact.
- Thai interface text is polite, plain and short.

## Evidence on Hand

- `CHANGELOG.md`: every release with its source and test results. `research/screens/`: screenshots from made-up data.
- `tests/fake-his.js` makes sample HIS files. No real figures, testimonials or time savings may be quoted: before / after timing has not been measured yet.

## Product Principles

1. Say what a number is based on, and what is missing, on the same screen.
2. Show the next person where a case stands.
3. Never issue or reuse a document number silently.
4. Keep the department's own words; explain only what the program itself adds.
5. Real work comes first: change a familiar screen only when it removes a step or a doubt.

## Accessibility & Inclusion

- Some users want larger, easier-to-read text (confirmed 29 Dec 2026). Exact size not decided. Current floor: 12px and 4.5:1 text contrast.
