# Monthly Exec-Summary Signals — 2026-04

Range: **2026-04-01 → 2026-04-30**  ·  Generated: 2026-05-17 06:49

> This file is raw, evidence-rich signal data for feeding to Claude. Each item is a single email reduced to a structured record. Use the headings as buckets; ignore items flagged LOW CONF if you want a tighter pass.

## At a Glance

- Total signals: **3**
- By bucket: GOING_WELL=1, NEEDS_FOCUS=1, RECOGNIZE=1
- By segment: CVUS=1, ICAR=1, IGS=1
- By magnitude: high=2, medium=1
- Direction (forward vs backward): backward=2, forward=1
- HIGH-magnitude items: **2** (see ★ section below)

## ★ High-Magnitude Reel

- **NPI launch slipping two weeks due to supplier qualification gap.**  *[MAG=HIGH · ESCALATED · FWD · GROWTH · VIP:DIRECT]*
    - _seg=ICAR · proj=NPI · metric=slip 2 weeks · sent=negative · horizon=immediate · attributed=Frederic Frugier · contrib=delivery · tags=npi-slip_
    - people: Frederic Frugier
    - evidence: "Slip of 2 weeks confirmed in Friday review."
    - growth: Communicated slip late; pushes upstream surprise.
    - from: Frederic Frugier · 2026-04-04 · subj: NPI slip - 2 weeks

- **Sutter signed off on WWPP scope after Erik's walkthrough.**  *[MAG=HIGH · VIP:ELT]*
    - _seg=CVUS · proj=WWPP · customer=Sutter · sent=positive · horizon=quarter · attributed=Erik Steen · contrib=customer · tags=wwpp,sutter_
    - people: Erik Steen
    - evidence: "Sutter team confirmed alignment on WWPP."
    - from: Jyoti Gera · 2026-04-01 · subj: Sutter WWPP review


## Going Well  (1)

### Segment: CVUS  (1)

#### WWPP  (1)

- **Sutter signed off on WWPP scope after Erik's walkthrough.**  *[MAG=HIGH · VIP:ELT]*
    - _seg=CVUS · proj=WWPP · customer=Sutter · sent=positive · horizon=quarter · attributed=Erik Steen · contrib=customer · tags=wwpp,sutter_
    - people: Erik Steen
    - evidence: "Sutter team confirmed alignment on WWPP."
    - from: Jyoti Gera · 2026-04-01 · subj: Sutter WWPP review


## Needs Focus  (1)

### Segment: ICAR  (1)

#### NPI  (1)

- **NPI launch slipping two weeks due to supplier qualification gap.**  *[MAG=HIGH · ESCALATED · FWD · GROWTH · VIP:DIRECT]*
    - _seg=ICAR · proj=NPI · metric=slip 2 weeks · sent=negative · horizon=immediate · attributed=Frederic Frugier · contrib=delivery · tags=npi-slip_
    - people: Frederic Frugier
    - evidence: "Slip of 2 weeks confirmed in Friday review."
    - growth: Communicated slip late; pushes upstream surprise.
    - from: Frederic Frugier · 2026-04-04 · subj: NPI slip - 2 weeks


## People to Recognize  (1)

### Segment: IGS  (1)

#### AAH  (1)

- **Recognized Vivek for closing the AAH demo gap on no notice.**
    - _seg=IGS · proj=AAH · customer=AAH · sent=positive · horizon=immediate · attributed=Vivek Sachdev · contrib=customer · tags=recognition,aah_
    - people: Vivek Sachdev
    - evidence: "Vivek pulled the demo together over the weekend."
    - from: Rishi Rane · 2026-04-09 · subj: Great work on the AAH demo


## Direct-Report Cross-Cut (preview — see perf_review.py for depth)

### Erik Steen  (1 signal(s))

- **Sutter signed off on WWPP scope after Erik's walkthrough.**  *[MAG=HIGH · VIP:ELT]*
    - _seg=CVUS · proj=WWPP · customer=Sutter · sent=positive · horizon=quarter · attributed=Erik Steen · contrib=customer · tags=wwpp,sutter_
    - people: Erik Steen
    - evidence: "Sutter team confirmed alignment on WWPP."
    - from: Jyoti Gera · 2026-04-01 · subj: Sutter WWPP review

### Frederic Frugier  (1 signal(s) · GROWTH=1)

- **NPI launch slipping two weeks due to supplier qualification gap.**  *[MAG=HIGH · ESCALATED · FWD · GROWTH · VIP:DIRECT]*
    - _seg=ICAR · proj=NPI · metric=slip 2 weeks · sent=negative · horizon=immediate · attributed=Frederic Frugier · contrib=delivery · tags=npi-slip_
    - people: Frederic Frugier
    - evidence: "Slip of 2 weeks confirmed in Friday review."
    - growth: Communicated slip late; pushes upstream surprise.
    - from: Frederic Frugier · 2026-04-04 · subj: NPI slip - 2 weeks

### Vivek Sachdev  (1 signal(s))

- **Recognized Vivek for closing the AAH demo gap on no notice.**
    - _seg=IGS · proj=AAH · customer=AAH · sent=positive · horizon=immediate · attributed=Vivek Sachdev · contrib=customer · tags=recognition,aah_
    - people: Vivek Sachdev
    - evidence: "Vivek pulled the demo together over the weekend."
    - from: Rishi Rane · 2026-04-09 · subj: Great work on the AAH demo

---

## Synthesis Hints (for Claude)

- Treat each bulleted item as a discrete, evidence-backed signal.
- Prefer HIGH magnitude and lower-confidence items grouped under their bucket.
- For Rishi's exec summary, produce: Going Well · Accomplishments · Needs Focus · Opportunities · Decisions · People to Recognize. Keep ELT register: plain, specific, no hype.
- For per-person performance evidence, use the Direct-Report Cross-Cut section.
- Ignore items flagged CONF=<0.5 unless they reinforce a theme already present in higher-conf items.

