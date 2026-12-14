"""Hidden rows that let the UBO platform's fieldwork checks tell where, when and how each face-to-face interview was filled in. Added
automatically to every face-to-face form "Gjenero formularin XLS" makes; each one can be switched off on the page.

The same rows, with the same names, as the platform's Form > Build (ubo-research: ubo_qi/formbuild/fieldwork_checks.py and stamps.py), so the
platform's checks read a form from either tool the same way. Owner, 13 Dec 2026: "with the form builder tool kobo-automatization, can we like add all
the things we need to add to each form automatically?"; "i want gps in three or four places, not just one (all in background) apart from the one they
input manually so we can compare".

Rows (none of them is a question the interviewer answers, except the building fact):
  * start_point   `gps_start` (start-geopoint): where the form was opened.
  * device_id     `deviceid`: the phone or browser the form was sent from.
  * bg_points     `gps_consent`, `gps_mid`, `gps_last` (background-geopoint with a trigger): the phone's position, taken by itself when the first
                  question, the question half way and the last question are answered. The GPS question the interviewer fills in stays as it was,
                  so the platform compares the two ("Entered GPS far from the phone's own").
  * stamps        hidden time stamps (calculate now() with a trigger): `t_core_start` on the first question (the first real answer, kept when the
                  question is answered again), `t_core_end` on the last, and a start and end per section. The platform reads the real length,
                  each section's time, waits, and whether two interviews were really answered at the same time.
  * audit         Kobo's audit log with answer changes and locations. KoboCollect only: Kobo's web form (Enketo) keeps no audit log and
                  ignores the row, so nothing changes there.
  * observe       one of four facts about the building, picked at random once per interview (`once(random())`), that a back-check asks again.
  * backcheck_pick `ubo_bc_pick`: one of the form's closed questions, picked at random once per interview and hidden, for the back-check to ask
                  again; the interviewer cannot know which one.
  * location_gate the form cannot be sent while location is turned off or refused; a weak signal is allowed (see `_gate`).
  * pages         one page per section (the form's style `pages`, each top-level section a `field-list` page), so a one-page form is no longer
                  filled in any order.
All of them work in Enketo (Android, iPhone or a computer's browser) and in KoboCollect, except the audit log (KoboCollect only). Pure: no I/O."""
import re

OPTIONS = ("start_point", "device_id", "bg_points", "stamps", "audit", "observe", "backcheck_pick", "pages", "location_gate")
DEFAULTS = {k: True for k in OPTIONS}
LABELS = {   # what the page shows next to each switch (Albanian, like the rest of the tool)
    "start_point": "Vendndodhja ku hapet formulari (pa pyetje)",
    "device_id": "ID e pajisjes",
    "bg_points": "GPS në sfond 3 herë gjatë intervistës (te pyetja e parë, në mes dhe në fund); GPS-i që shënon anketuesi mbetet, për krahasim",
    "stamps": "Shenja kohe të fshehura për çdo seksion (fillimi i vërtetë, koha e çdo seksioni, pritjet)",
    "audit": "Regjistri i auditimit me ndryshimet, vendndodhjet, kush e përdor telefonin dhe arsyen e çdo ndryshimi pas përfundimit (vetëm KoboCollect; Enketo e injoron)",
    "observe": "Një pyetje e rastësishme për ndërtesën (ngjyra e derës, katet…) që e pyet sërish kontrolli",
    "backcheck_pick": "Një pyetje e fshehur e zgjedhur rastësisht që e pyet sërish kontrolli",
    "pages": "Një faqe për çdo seksion",
    "location_gate": "Formulari nuk dërgohet kur vendndodhja është e fikur ose e ndaluar (sinjali i dobët lejohet)",
}
OBS_LIST = "ubo_door_colour"
TEXT = {
    "obs_1": {"sq": "Sa kate ka ndërtesa?", "en": "How many floors does the building have?", "sr": "Koliko spratova ima zgrada?"},
    "obs_2": {"sq": "Çfarë ngjyre ka dera kryesore ose porta?", "en": "What colour is the main door or gate?",
              "sr": "Koje je boje glavna vrata ili kapija?"},
    "obs_3": {"sq": "Sa familje jetojnë në këtë hyrje?", "en": "How many households live at this entrance?",
              "sr": "Koliko domaćinstava živi u ovom ulazu?"},
    "obs_4": {"sq": "A ka mur ose gardh përpara?", "en": "Is there a wall or fence at the front?", "sr": "Da li ispred postoji zid ili ograda?"},
    "loc_warn": {"sq": "Telefoni ende nuk e ka ndarë vendndodhjen. Nëse vendndodhja është e fikur ose nuk lejohet për këtë formular, ndizeni "
                       "tani: formulari nuk mund të dërgohet pa të. Sinjali i dobët nuk është problem.",
                 "en": "The phone has not shared its location yet. If location is turned off or not allowed for this form, turn it on now: the "
                       "form cannot be sent without it. A weak signal is fine.",
                 "sr": "Telefon još nije podelio lokaciju. Ako je lokacija isključena ili nije dozvoljena za ovaj upitnik, uključite je sada: upitnik "
                       "se ne može poslati bez nje. Slab signal nije problem."},
    "gate": {"sq": "Kontrolli i vendndodhjes: shënojeni për të përfunduar.", "en": "Location check: tick to finish.",
             "sr": "Provera lokacije: označite da završite."},
    "open": {"sq": "Për të plotësuar këtë formular, vendndodhja duhet të jetë e ndezur dhe e lejuar për të. Shënojeni kur të jetë e ndezur.",
             "en": "To fill in this form, location must be turned on and allowed for it. Tick when it is on.",
             "sr": "Da biste popunili ovaj upitnik, lokacija mora biti uključena i dozvoljena za njega. Označite kada je uključena."},
    "open_msg": {"sq": "Vendndodhja është e fikur ose nuk lejohet për këtë formular. Ndizeni dhe lejojeni (në shfletues: ikona e drynit pranë "
                       "adresës; në KoboCollect: cilësimi i vendndodhjes së telefonit), pastaj hiqeni dhe shënojeni sërish. Nëse është tashmë e "
                       "ndezur, prisni pak sekonda ose dilni jashtë; pas dy minutash formulari ju lejon të vazhdoni.",
                 "en": "Location is turned off or not allowed for this form. Turn it on and allow it (in the browser: the lock icon next to the "
                       "address; in KoboCollect: the phone's location setting), then untick and tick again. If it is already on, wait a few seconds "
                       "or step outside; after two minutes the form lets you go on.",
                 "sr": "Lokacija je isključena ili nije dozvoljena za ovaj upitnik. Uključite je i dozvolite (u pregledaču: ikona katanca pored "
                       "adrese; u KoboCollect-u: podešavanje lokacije telefona), zatim poništite i ponovo označite. Ako je već uključena, sačekajte "
                       "nekoliko sekundi ili izađite napolje; posle dva minuta upitnik vam dozvoljava da nastavite."},
    "gate_on": {"sq": "Vendndodhja është e ndezur", "en": "Location is on", "sr": "Lokacija je uključena"},
    "looking": {"sq": "Po kërkohet vendndodhja. Kjo zgjat disa sekonda; nëse telefoni pyet, prekni Lejo.",
                "en": "Looking for the location. This takes a few seconds; if the phone asks, tap Allow.",
                "sr": "Traži se lokacija. Ovo traje nekoliko sekundi; ako telefon pita, dodirnite Dozvoli."},
    "found": {"sq": "Vendndodhja u gjet. Mund të vazhdoni.", "en": "Location found. You can go on.", "sr": "Lokacija je pronađena. Možete nastaviti."},
    "gate_msg": {"sq": "Vendndodhja është e fikur ose nuk lejohet për këtë formular. Ndizeni dhe lejojeni (në shfletues: ikona e drynit pranë "
                       "adresës; në KoboCollect: cilësimi i vendndodhjes së telefonit), pastaj hiqeni dhe shënojeni sërish dhe dërgojeni. Formulari nuk "
                       "mund të dërgohet pa të. Nëse vendndodhja është tashmë e ndezur, dilni jashtë ose afër dritares dhe shënojeni sërish. Dy minuta pas "
                       "shënimit të parë formulari mund të dërgohet pa vendndodhje, dhe shënohet si i dërguar pa të.",
                 "en": "Location is turned off or not allowed for this form. Turn it on and allow it (in the browser: the lock icon next to the "
                       "address; in KoboCollect: the phone's location setting), then untick and tick again and send. The form cannot be sent without "
                       "it. If location is already on, step outside or near a window and tick again. Two minutes after the first tick the form can be sent "
                       "without a location, and it is marked as sent without one.",
                 "sr": "Lokacija je isključena ili nije dozvoljena za ovaj upitnik. Uključite je i dozvolite (u pregledaču: ikona katanca pored "
                       "adrese; u KoboCollect-u: podešavanje lokacije telefona), zatim poništite i ponovo označite i pošaljite. Upitnik se ne može "
                       "poslati bez nje. Ako je lokacija već uključena, izađite napolje ili priđite prozoru i ponovo označite. Dva minuta posle prvog "
                       "označavanja upitnik se može poslati bez lokacije, i beleži se kao poslat bez nje."},
    "yes": {"sq": "Po", "en": "Yes", "sr": "Da"}, "no": {"sq": "Jo", "en": "No", "sr": "Ne"},
    "white": {"sq": "E bardhë", "en": "White", "sr": "Bela"}, "dark": {"sq": "E zezë ose e errët", "en": "Black or dark", "sr": "Crna ili tamna"},
    "brown": {"sq": "Kafe ose dru", "en": "Brown or wood", "sr": "Braon ili drvo"}, "grey": {"sq": "Gri ose metal", "en": "Grey or metal", "sr": "Siva ili metal"},
    "red": {"sq": "E kuqe", "en": "Red", "sr": "Crvena"}, "green": {"sq": "E gjelbër", "en": "Green", "sr": "Zelena"},
    "blue": {"sq": "E kaltër", "en": "Blue", "sr": "Plava"}, "other": {"sq": "Tjetër", "en": "Other", "sr": "Drugo"},
}
YESNO = "ubo_yes_no"
GATE_LIST = "ubo_loc_on"
OPEN_WAIT_S = 120
GATE_WAIT_EXPR = "(${gps_gate_t} != '' and decimal-date-time(now()) - decimal-date-time(${gps_gate_t}) > %d div 86400)" % 120      # the first-page box lets a phone with location ON but no reading yet go on after this long (the last box still holds)
POINTS = ("gps_consent", "gps_mid", "gps_last")      # with the opened point and the one taken at the tick: what the location gate reads
META_TYPES = {"start", "end", "today", "deviceid", "username", "start-geopoint", "background-geopoint", "audit", "note", "calculate", "hidden",
              "background-audio"}
CLOSED_RX = re.compile(r"^select_one\b")
# Same as the platform (D-FORM-AUDIT-WHO-1, 14 Dec 2026): KoboCollect also asks who is using the phone when the form opens (identify-user: each
# event of the log carries that name, so one phone under two names shows inside one interview) and asks for a reason before a finished interview is
# changed (track-changes-reasons=on-form-edit). docs.getodk.org/form-audit-log
AUDIT_PARAMETERS = ("location-priority=balanced location-min-interval=60 location-max-age=120 track-changes=true identify-user=true "
                    "track-changes-reasons=on-form-edit")


def options(raw=None):
    """The switches: every option on unless switched off (unknown keys are ignored)."""
    out = dict(DEFAULTS)
    out.update({k: bool(v) for k, v in (raw or {}).items() if k in DEFAULTS})
    return out


def _base(t):
    return str(t or "").split(" ")[0]


def _questions(survey, skip=()):
    """The names of the questions outside any repeat, in form order (never a group, note, calculation or metadata row)."""
    depth, out = 0, []
    for r in survey:
        t, name = _base(r.get("type")), str(r.get("name") or "")
        if t in ("begin_repeat", "begin repeat"):
            depth += 1
        elif t in ("end_repeat", "end repeat"):
            depth = max(0, depth - 1)
        elif depth == 0 and name and name not in skip and t not in META_TYPES and t != "geopoint" and not t.startswith(("begin", "end_", "end ")):
            out.append(name)
    return out


OWN_GROUPS = ("ubo_loc_open", "ubo_loc_end")


def _sections(survey):
    """{top-level group name: its question names outside any repeat}, in form order."""
    stack, out = [], {}
    for r in survey:
        t, name = _base(r.get("type")), str(r.get("name") or "")
        if t in ("begin_group", "begin_repeat", "begin"):
            stack.append((name, t == "begin_repeat" or name in OWN_GROUPS))   # the location boxes' own screens are not sections
            continue
        if t in ("end_group", "end_repeat", "end"):
            if stack:
                stack.pop()
            continue
        if stack and not any(s[1] for s in stack) and name and t not in META_TYPES and t != "geopoint":
            out.setdefault(stack[0][0], []).append(name)
    return out


def _stamp(name, trigger, keep_first):
    return {"type": "calculate", "name": name, "calculation": "coalesce(${%s}, now())" % name if keep_first else "now()",
            "trigger": "${%s}" % trigger}


def _text(key, codes):
    return [TEXT[key].get(c, TEXT[key]["sq"]) for c in codes]


def add(survey, choices, settings, lang_codes=("sq",), opts=None, skip=()):
    """The survey, choices and settings with the hidden rows added (new lists; the inputs are not changed). A row whose name the form already has is
    never added again. `skip`: question names that are not interview questions (the interviewer, the closing contact questions). `lang_codes`: one
    code per label column, in order."""
    o = options(opts)
    survey, choices, settings = [dict(r) for r in survey], [dict(c) for c in choices], [dict(s) for s in settings]
    taken = {str(r.get("name") or "") for r in survey}
    types = {_base(r.get("type")) for r in survey}
    qs = _questions(survey, set(skip))
    head = []
    if o["start_point"] and "start-geopoint" not in types and "gps_start" not in taken:
        head.append({"type": "start-geopoint", "name": "gps_start"})
    if o["device_id"] and "deviceid" not in types and "deviceid" not in taken:
        head.append({"type": "deviceid", "name": "deviceid"})
    if o["audit"] and "audit" not in types:
        head.append({"type": "audit", "name": "audit", "parameters": AUDIT_PARAMETERS})
    if o["stamps"] and qs:
        rows = [_stamp("t_core_start", qs[0], True), _stamp("t_core_end", qs[-1], False)]
        used = {"t_core_start", "t_core_end"}
        for g, names in _sections(survey).items():
            names = [n for n in names if n in qs]
            key = re.sub(r"[^\w]+", "_", g).strip("_")[:40] or "section"
            a, b = "t_%s_start" % key, "t_%s_end" % key
            if not names or key == "core" or a in used or b in used:
                continue
            used |= {a, b}
            rows += [_stamp(a, names[0], True), _stamp(b, names[-1], False)]
        head += [r for r in rows if r["name"] not in taken]
    at = len([r for r in survey if _base(r.get("type")) in ("start", "end")])
    survey[at:at] = head
    tail = []
    if o["bg_points"] and qs and "gps_consent" not in taken:
        first, last = qs[0], qs[-1]
        tail.append({"type": "background-geopoint", "name": "gps_consent", "trigger": "${%s}" % first})
        if len(qs) >= 4 and "gps_mid" not in taken:      # as the platform: at least two questions between the first and the last
            tail.append({"type": "background-geopoint", "name": "gps_mid", "trigger": "${%s}" % qs[(len(qs) - 1) // 2]})
        if last != first and "gps_last" not in taken:
            tail.append({"type": "background-geopoint", "name": "gps_last", "trigger": "${%s}" % last})
    if o["backcheck_pick"] and "ubo_bc_pick" not in taken:
        closed = [r["name"] for r in survey if CLOSED_RX.match(str(r.get("type") or "")) and r.get("name") in qs]
        if len(closed) >= 2:
            tail.append({"type": "calculate", "name": "ubo_bc_pick",
                         "calculation": "once(selected-at('%s', int(random() * %d)))" % (" ".join(closed), len(closed))})
    if o["observe"] and "ubo_pick" not in taken:
        tail.append({"type": "calculate", "name": "ubo_pick", "calculation": "once(int(random() * 4) + 1)"})
        tail.append({"type": "integer", "name": "ubo_obs_1", "label": _text("obs_1", lang_codes), "required": "true",
                     "relevant": "${ubo_pick} = 1", "constraint": ". >= 1 and . <= 60"})
        tail.append({"type": "select_one %s" % OBS_LIST, "name": "ubo_obs_2", "label": _text("obs_2", lang_codes), "required": "true",
                     "relevant": "${ubo_pick} = 2"})
        tail.append({"type": "integer", "name": "ubo_obs_3", "label": _text("obs_3", lang_codes), "required": "true",
                     "relevant": "${ubo_pick} = 3", "constraint": ". >= 1 and . <= 200"})
        tail.append({"type": "select_one %s" % YESNO, "name": "ubo_obs_4", "label": _text("obs_4", lang_codes), "required": "true",
                     "relevant": "${ubo_pick} = 4"})
        lists = {c.get("list_name") for c in choices}
        if OBS_LIST not in lists:
            choices += [{"list_name": OBS_LIST, "name": k, "label": _text(k, lang_codes)}
                        for k in ("white", "dark", "brown", "grey", "red", "green", "blue", "other")]
        if YESNO not in lists:
            choices += [{"list_name": YESNO, "name": k, "label": _text(k, lang_codes)} for k in ("yes", "no")]
    survey += tail
    if o["location_gate"] and "gps_gate" not in taken:
        survey, choices = _gate(survey, choices, lang_codes, qs)
    if o["pages"]:
        survey = _pages(survey)
        if settings:
            style = str(settings[0].get("style") or "")
            if "pages" not in style.split():
                settings[0]["style"] = (style + " pages").strip()
        else:
            settings = [{"style": "pages"}]
    return survey, choices, settings


def _gate(survey, choices, lang_codes, qs):
    """The location gate (as the platform's D-FORM-LOCATION-GATE-1; owner, 13 Dec 2026: "i dont want it when gps doesnt work, i want it when it's
    turned off, the form not to work"): a required last tick that cannot be sent unless one of the points the form took by itself holds a
    position, one more point taken at the tick, and a warning after the first question while none has arrived. Neither Enketo nor KoboCollect
    tells the form WHY a reading failed (Enketo writes an empty value on any error and waits with no time limit; Collect tries about 20 seconds),
    so "off or refused" is told from "weak signal" by the number of tries: off or refused leaves every try empty; with location on, one of the
    tries spread over the interview gets a reading (the phone falls back to Wi-Fi and mobile masts). The tick is a box, not Enketo's acknowledge
    (a radio button that cannot be unticked), so the interviewer can turn location on and tick again."""
    start = next((str(r.get("name")) for r in survey if _base(r.get("type")) == "start-geopoint" and r.get("name")), None)
    names = {str(r.get("name") or "") for r in survey}
    if not start:
        return survey, choices
    have = [start] + [p for p in POINTS if p in names]
    dev = next((str(r.get("name")) for r in survey if _base(r.get("type")) == "deviceid" and r.get("name")), None)
    if not dev:                                     # the gate tells KoboCollect from a web form by the device id
        dev = "deviceid" if "deviceid" not in names else "ubo_deviceid"
        at = len([r for r in survey if _base(r.get("type")) in ("start", "end", "start-geopoint")])
        survey = survey[:at] + [{"type": "deviceid", "name": dev}] + survey[at:]
    survey = survey + [
        {"type": "background-geopoint", "name": "gps_gate_pt", "trigger": "${gps_gate}"},
        # two minutes after the FIRST tick the form can be sent without a position (location on, no reading); the platform flags it
        {"type": "calculate", "name": "gps_gate_t", "calculation": "coalesce(${gps_gate_t}, now())", "trigger": "${gps_gate}"},
    ] + _box("gps_gate", "gate", "gate_msg", ["${%s} != ''" % p for p in have + ["gps_gate_pt"]], [GATE_WAIT_EXPR], dev, lang_codes)
    if GATE_LIST not in {c.get("list_name") for c in choices}:
        choices = choices + [{"list_name": GATE_LIST, "name": "on", "label": _text("gate_on", lang_codes)}]
    if "gps_open" not in names:                     # owner, 13 Dec 2026: "at the start when it opens ... say that ... gps has to be turned on"
        meta = META_TYPES - {"note"}
        at = next((i for i, r in enumerate(survey) if _base(r.get("type")) not in meta), len(survey))
        opened = next((str(r.get("name")) for r in survey if _base(r.get("type")) == "start" and r.get("name")), None)
        wait = ["decimal-date-time(now()) - decimal-date-time(${%s}) > %d div 86400" % (opened, OPEN_WAIT_S)] if opened else []
        survey[at:at] = [{"type": "background-geopoint", "name": "gps_open_pt", "trigger": "${gps_open}"}] + _box(
            "gps_open", "open", "open_msg", ["${%s} != ''" % start, "${gps_open_pt} != ''"], wait, dev, lang_codes)
    if qs and "ubo_loc_warn" not in names:          # a live warning after the first question: gone as soon as one point arrives; never blocks
        at = next(i for i, r in enumerate(survey) if str(r.get("name") or "") == qs[0]) + 1
        early = [start] + (["gps_consent"] if "gps_consent" in names else [])
        survey.insert(at, {"type": "note", "name": "ubo_loc_warn", "label": _text("loc_warn", lang_codes),
                           "relevant": " and ".join("${%s} = ''" % p for p in early)})
    return survey, choices


def _box(name, label, msg, points, wait, dev, lang_codes):
    """A location tick box and its live status, as the platform (owner's real-phone test, 13 Dec 2026: "Even though location is on" / "But i can
    proceed"). Enketo checks a box's constraint at the tick, before the location the tick asks for arrives, and not again until Next (its live
    re-check is off in Kobo), so a constraint on the box showed "location is off" on a phone with location on. In a web form the block sits on a
    note shown only while no point has arrived ("Looking for the location"), checked at Next or Send; "Location found" replaces it when one
    arrives. KoboCollect checks only on swipe, so there the box keeps the check (its device id starts with "collect:"). One screen: a
    `field-list` group; the points stay outside it, so their export names do not change."""
    found = "(%s)" % " or ".join(points)
    ok = " or ".join(points + wait)
    collect = "starts-with(${%s}, 'collect:')" % dev
    ticked = "${%s} != ''" % name
    group = "ubo_loc_open" if name == "gps_open" else "ubo_loc_end"
    return [{"type": "begin_group", "name": group, "appearance": "field-list"},
            {"type": "select_multiple %s" % GATE_LIST, "name": name, "label": _text(label, lang_codes), "required": "true",
             "constraint": "not(%s) or %s" % (collect, ok), "constraint_message": _text(msg, lang_codes)},
            {"type": "note", "name": name + "_wait", "label": _text("looking", lang_codes), "calculation": "'…'",   # checked only with a value
             "relevant": "%s and not%s" % (ticked, found), "constraint": "%s or %s" % (collect, ok), "constraint_message": _text(msg, lang_codes)},
            {"type": "note", "name": name + "_ok", "label": _text("found", lang_codes), "relevant": "%s and %s" % (ticked, found)},
            {"type": "end_group", "name": group}]


def _pages(survey):
    """Each top-level group (a section) becomes one page (`field-list`), unless it holds a repeat or another group (Enketo and Collect show a
    field-list with a nested group or repeat badly). A group that already has an appearance keeps it."""
    out = [dict(r) for r in survey]
    i = 0
    while i < len(out):
        if _base(out[i].get("type")) == "begin_group":
            depth, j, nested = 1, i + 1, False
            while j < len(out) and depth:
                t = _base(out[j].get("type"))
                if t in ("begin_group", "begin_repeat"):
                    depth += 1
                    nested = True
                elif t in ("end_group", "end_repeat"):
                    depth -= 1
                j += 1
            if not nested and not out[i].get("appearance"):
                out[i]["appearance"] = "field-list"
            i = j
        else:
            i += 1
    return out
