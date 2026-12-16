"""Pure decision rules for the Gmail watcher: no Gmail, workbook, or file access.

Kept separate from gmail_archive.py so every rule can be tested without a mailbox.

Bump RULES_VERSION whenever a rule here changes an outcome. The next live run then
re-reviews older job mail once under the new rules and repairs what it had misfiled.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Any

RULES_VERSION = "2026-12-15.1"

NOT_JOB_MAIL = "Not Job Correspondence"
MOVED = "Filed Under Another Application"
RETIRED_KINDS = {NOT_JOB_MAIL, MOVED}
POSITION_CLOSED = "Position Closed"
REFERRAL = "Referral"
INTERVIEW_KINDS = {"Interview Invite", "Scheduling", "Assessment"}
# A re-review may replace a logged label only with a verdict at least this certain.
RELABEL_CONFIDENCE = 0.85


@dataclass
class Classification:
    kind: str
    confidence: float
    reason: str


def norm(text: Any) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9]+", " ", str(text or "").lower())).strip()


def compact_norm(text: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(text or "").lower())


# --- Text preparation -------------------------------------------------------

_URL = re.compile(r"(?i)\b(?:https?://|www\.)[^\s<>()\[\]]+")
_QUOTE_START = re.compile(
    r"(?im)^\s*-{2,}\s*original message\s*-{2,}"
    r"|^\s*_{10,}\s*$"
    r"|^\s*>?\s*on\s.{5,200}?\swrote:"
    r"|^\s*from:\s.{1,200}?\n\s*(?:sent|date|to):\s"
)


def strip_urls(text: str) -> str:
    """Drop links: tracking URLs contain digit runs that look like requisition IDs."""
    return _URL.sub(" ", str(text or ""))


def strip_quoted(text: str) -> str:
    """Drop the quoted history under a reply so it is judged on its own words."""
    text = str(text or "")
    if re.search(r"(?i)forwarded message", text[:400]):
        return text
    match = _QUOTE_START.search(text)
    return text[: match.start()] if match and text[: match.start()].strip() else text


def sentences(text: str) -> list[str]:
    flat = re.sub(r"\s+", " ", strip_urls(text))
    return [n for n in (norm(s) for s in re.split(r"(?<=[.!?;])\s+|[|•]", flat)) if n]


# --- Classification ---------------------------------------------------------

# "If you were not selected..." and "if selected, you may be asked for a video
# interview" describe what could happen, not what did.
# Likewise "we notify candidates who are no longer under consideration".
_CONDITIONAL = re.compile(
    r"\b(?:if|should you|in the event|in case|whether|unless)\b(?!.*\bunfortunately\b)"
    r"|\b(?:candidates|applicants|those|individuals|anyone) (?:who|that|not)\b"
)

_ADVANCE = r"(?:mov(?:e|ed|ing)|proceed(?:ed|ing)?|progress(?:ed|ing)?|advanc(?:e|ed|ing)|continu(?:e|ed|ing)|go(?:ing)? forward)"
_PEOPLE = r"(?:candidate|applicant|finalist|individual)s?"

_REJECTION = [re.compile(p) for p in (
    rf"\b(?:decided|chosen|elected|opted|decision|choice) (?:\w+ ){{0,3}}?(?:not to|to not|against|not) (?:be )?{_ADVANCE}",
    r"\b(?:unable|not able|won t be able|not be able) to (?:invite|offer|advance|progress) you\b",
    r"\b(?:don t|do not) (?:think|believe|feel) (?:\w+ ){0,6}?(?:fit|match)\b",
    rf"\b(?:will not|won t|are not|aren t|re not|not be|cannot|can t|unable to|not able to) (?:be )?{_ADVANCE} (?:\w+ ){{0,2}}?(?:forward|with|your|you)\b",
    rf"\b(?:will not|not|unable to) be (?:proceeding|progressing)\b|\bwe are not proceeding\b",
    rf"\b(?:{_ADVANCE}|pursu(?:e|ed|ing)|select(?:ed|ing)?|cho(?:se|sen|ose)) (?:\w+ ){{0,3}}?(?:other|another|different|with a) (?:\w+ ){{0,3}}?{_PEOPLE}\b",
    rf"\b{_ADVANCE} (?:\w+ ){{0,2}}?with {_PEOPLE} (?:whose|who|with|that)\b",
    rf"\b(?:{_PEOPLE}|qualifications|experience)\b.{{0,120}}\b(?:more closely|better|more directly|more strongly) (?:align|match|fit|suit|meet)",
    rf"\b{_PEOPLE}\b.{{0,120}}\balign\w* more closely\b",
    r"\b(?:background|experience|qualifications|profile|skills)\b.{0,40}\b(?:isn t|is not|aren t|are not|not) (?:as |a |the )?(?:closely |strong |good )?(?:aligned|match|fit)\b",
    r"\b(?:not|wasn t|isn t) (?:quite )?(?:a|the) (?:perfect|right|good|solid|strong|great|best|ideal) (?:match|fit)\b",
    r"\b(?:don t|do not|didn t|did not|not) see a (?:solid|strong|good) fit\b",
    r"\bno longer (?:under consideration|being considered|in consideration|considering)\b",
    r"\b(?:did not|didn t) select you\b|\bnot (?:been )?selected\b",
    r"\b(?:regret to inform|regretfully)\b",
    r"\b(?:was|were|been) (?:unsuccessful|not successful)\b|\bnot been successful\b",
    r"\bopportunity didn t work out\b",
    r"\b(?:do not|don t) (?:\w+ ){0,4}?have an? (?:position|role|opening)\b",
)]

# Courtesy lines that close most rejections but also receipts and marketing. Never enough to
# reject on their own; they only flag the message for a person to read.
_SOFT_REJECTION = [re.compile(p) for p in (
    r"\bkeep your (?:resume|details|profile|information) on file\b",
    r"\bwish you (?:\w+ ){0,5}?(?:in|with) your (?:job )?search\b",
    r"\bwish you (?:\w+ ){0,5}?future endeavou?rs\b",
    r"\bprofile will remain\b.*\bdatabase\b",
)]

_CLOSED = [re.compile(p) for p in (
    r"\b(?:have|has|had|we ve|been|was|is) (?:now |already |since )?filled\b.{0,40}\b(?:position|role|opening|job)\b",
    r"\b(?:position|role|opening|job|requisition)\b.{0,60}\b(?:has|have|was|is) (?:now |already |since )?(?:been )?(?:filled|closed|cancell?ed|withdrawn)\b",
    r"\bno longer (?:hiring|recruiting)\b",
    r"\b(?:position|role|opening|job|requisition)\b.{0,40}\bno longer (?:available|open|active)\b",
    r"\bdecided not to fill\b",
)]

_OFFER = [re.compile(p) for p in (
    r"\bpleased to offer you\b(?! (?:the|an) (?:opportunity|chance|interview))",
    r"\bwould like to offer you the position\b",
    r"\bformal offer of employment\b",
    r"\b(?:attached is )?your offer letter\b",
)]

_WITHDRAWAL = [re.compile(p) for p in (
    r"\byou (?:have )?(?:withdrew|withdrawn)\b",
    r"\byour withdrawal\b",
    r"\brequest to withdraw\b",
    r"\bi (?:withdraw|am withdrawing|have withdrawn|would like to withdraw)\b",
)]

# An actual request to this person, strong enough to outrank an application receipt.
_INTERVIEW_REQUEST = [re.compile(p) for p in (
    r"\binterview (?:invitation|invite|confirmation)\b",
    r"\binvit(?:e|ed|ing) you (?:\w+ ){0,3}?interview\b",
    r"\b(?:like|want|love|ready|need|reach\w* out) (?:\w+ ){0,3}?(?:schedule|set up|arrange) (?:\w+ ){0,4}?interview\b",
    r"\b(?:would|d) like to interview you\b",
    r"\bnext step is an? (?:\w+ )?interview\b",
    r"\bbook a call\b",
    r"\b(?:select|choose|pick) a time for your interview\b",
    r"\byour interview (?:\w+ ){0,6}?(?:has been|is) (?:scheduled|confirmed)\b",
)]
_INTERVIEW_CANCELLED = [re.compile(r"\bcancel\w* your (?:\w+ )?interview\b|\binterview\b.{0,120}\b(?:was|has been|is) cancell?ed\b")]
# An employee referral invites an application; it is neither a receipt nor recruiter contact.
_REFERRAL = [re.compile(r"\byou (?:have been|were|ve been) referred (?:for|to)\b")]
_INTERVIEW_MENTION = [re.compile(p) for p in (
    r"\bschedul\w+ (?:\w+ ){0,2}?interview\b",
    r"\b(?:phone|video|virtual|onsite|panel) interview\b",
    r"\bmeet (?:with )?the team\b",
    r"\bnext round\b",
    r"\bwould like to interview\b",
)]
_ASSESSMENT = [re.compile(p) for p in (
    r"\b(?:complete|take|finish|start|begin|invited? (?:you )?to) (?:\w+ ){0,4}?(?:assessment|skills test|coding challenge|take home|case study)\b",
    r"\b(?:assessment|coding challenge) (?:invitation|invite|link)\b",
)]
_SCHEDULING = [re.compile(p) for p in (
    r"\b(?:share|send|provide|confirm) (?:\w+ ){0,3}?availability\b",
    r"\bschedul(?:e|ing) (?:a time|a call|link)\b",
    r"\bcalendar invit(?:e|ation)\b",
    r"\bcalendly\b",
    r"\bavailable times\b",
)]
_SCREENING = [re.compile(p) for p in (
    r"\b(?:screening|introductory|intro) call\b",
    r"\b(?:recruiter|talent|initial) screen\b",
)]

_ASKS_TO_MEET = re.compile(r"\b(?:schedul\w+|set up|arrange|book|availab\w+|invite you)\b")

_RECEIPT = [re.compile(p) for p in (
    r"\b(?:we|ve|have|successfully) (?:have )?(?:successfully )?received your (?:\w+ ){0,2}?(?:application|resume|submission)\b",
    r"\bapplication (?:\w+ ){0,12}?(?:has been|was) (?:successfully )?(?:received|submitted)\b",
    r"\b(?:application|resume) received\b",
    r"\b(?:will|ll) (?:be )?(?:carefully )?review(?:ing|ed)? your (?:application|profile|resume|background|qualifications)\b",
    r"\bapplication (?:will|is) be(?:ing)? (?:reviewed|evaluated)\b",
    r"\byour resume will be (?:carefully )?reviewed\b",
    r"\bapplication will be taken into careful consideration\b",
)]
_THANKS = [re.compile(p) for p in (
    r"\b(?:thank you|thanks) for (?:\w+ ){0,5}?(?:submit\w*|apply\w*|your (?:\w+ )?application)\b",
    r"\bappreciate your application\b",
    r"\bsubmitted your application\b",
    r"\byour (?:recent )?(?:job )?application (?:with|to|for|at)\b",
)]
_FOLLOW_UP = [re.compile(r"\b(?:follow\w* up|checking in) on your application\b|\bstatus of your application\b")]
_ADMIN = [re.compile(
    r"\bverify (?:your )?candidate account\b|\bactivate your (?:candidate )?account\b|\bcandidate account\b"
    r"|\bconfirm your identity\b|\breset your password\b|\bverification code\b"
)]
_OUTREACH = [re.compile(
    r"\brecruiter\b|\btalent acquisition\b|\bhiring team\b|\bsourcer\b|\brecruiting team\b|\bopen role\b|\bopportunity at\b"
)]

_INCOMPLETE = re.compile(
    r"\bpending task\b|\bcomplete (?:the |your )(?:pending|remaining|missing)\b|\bfinish (?:submitting )?your application\b"
    r"|\bapplication (?:is|remains) incomplete\b"
)


def _find(sents: list[str], patterns: list[re.Pattern], allow_conditional: bool = False) -> str | None:
    for sentence in sents:
        for pattern in patterns:
            match = pattern.search(sentence)
            if match and (allow_conditional or not _CONDITIONAL.search(sentence[: match.start()])):
                return match.group(0)
    return None


def classify(subject: str, body: str, sender: str = "") -> Classification:
    """Label one message from its own words. Outcomes outrank courtesy language."""
    sents = sentences(subject) + sentences(strip_quoted(body))
    receipt = _find(sents, _RECEIPT)
    thanks = _find(sents, _THANKS)

    hit = _find(sents, _REJECTION)
    if hit:
        return Classification("Rejection", 0.97, f"States a rejection: '{hit}'.")
    hit = _find(sents, _CLOSED)
    if hit:
        return Classification(POSITION_CLOSED, 0.95, f"States the opening is filled or closed: '{hit}'.")
    hit = _find(sents, _OFFER)
    if hit:
        return Classification("Offer", 0.96, f"Contains offer signal: '{hit}'.")
    hit = _find(sents, _WITHDRAWAL)
    if hit:
        return Classification("Withdrawal", 0.95, f"Contains candidate-initiated withdrawal signal: '{hit}'.")
    hit = _find(sents, _INTERVIEW_CANCELLED)
    if hit:
        return Classification("Scheduling", 0.88, f"Cancels an interview: '{hit}'.")
    hit = _find(sents, _INTERVIEW_REQUEST)
    if hit:
        return Classification("Interview Invite", 0.93, f"Requests an interview: '{hit}'.")
    hit = _find(sents, _REFERRAL)
    if hit:
        return Classification(REFERRAL, 0.90, f"Employee referral inviting an application: '{hit}'.")
    if receipt:
        return Classification("Application Confirmation", 0.92, f"Acknowledges an application: '{receipt}'.")
    hit = _find(sents, _INTERVIEW_MENTION)
    if hit:
        return Classification("Interview Invite", 0.90, f"Contains interview signal: '{hit}'.")
    hit = _find(sents, _ASSESSMENT)
    if hit:
        return Classification("Assessment", 0.90, f"Asks for an assessment: '{hit}'.")
    hit = _find(sents, _SCHEDULING)
    if hit:
        return Classification("Scheduling", 0.88, f"Contains scheduling signal: '{hit}'.")
    hit = _find(sents, _SCREENING)
    # Receipts often explain that a recruiter screen comes next; only a request counts then.
    if hit and (not thanks or _find([x for x in sents if hit in x], [_ASKS_TO_MEET])):
        return Classification("Screening Request", 0.88, f"Contains screening signal: '{hit}'.")
    if thanks:
        return Classification("Application Confirmation", 0.88, f"Acknowledges an application: '{thanks}'.")
    hit = _find(sents, _SOFT_REJECTION)
    if hit:
        return Classification("Follow-up", 0.60, f"REVIEW: may be a rejection, only courtesy wording found: '{hit}'.")
    if is_ats_sender(sender) and re.search(r"\byour interest in\b", norm(subject)):
        return Classification("Application Confirmation", 0.86, "Applicant-system status message with no stronger outcome.")
    hit = _find(sents, _FOLLOW_UP, allow_conditional=True)
    if hit:
        return Classification("Follow-up", 0.78, f"Contains follow-up signal: '{hit}'.")
    hit = _find(sents, _ADMIN, allow_conditional=True)
    if hit:
        return Classification("Administrative", 0.90, f"Contains candidate-account signal: '{hit}'.")
    hit = _find(sents, _OUTREACH, allow_conditional=True)
    if hit:
        return Classification("Recruiter Outreach", 0.72, f"Contains recruiter/talent signal without stronger outcome: '{hit}'.")
    return Classification("Other", 0.40, "No strong employment lifecycle signal found in subject/body.")


def is_administrative_account_email(subject: str, body: str) -> bool:
    if classify(subject, body).confidence >= RELABEL_CONFIDENCE and classify(subject, body).kind != "Administrative":
        return False
    return bool(re.search(
        r"\b(?:verify|activate) (?:your )?(?:candidate |email )?(?:account|email|address)\b|\bcandidate account verification\b"
        r"|\b(?:set|reset) your password\b|\baccess your (?:\w+ )?(?:applicant|candidate) profile\b", norm(f"{subject} {body}")))


def is_non_substantive_recruiting_email(subject: str, body: str) -> bool:
    return bool(re.search(
        r"\bhow was your (?:\w+ )?(?:recruiting|interview|candidate) experience\b|\bshare your interview feedback\b"
        r"|\brate your (?:\w+ ){0,3}?experiences?\b|\b(?:candidate|recruiting) experience survey\b|\btake our candidate survey\b"
        r"|\b(?:about|feedback on) your recruiting experience\b", norm(f"{subject} {body}")))


def is_incomplete_application(subject: str, body: str) -> bool:
    """True when a receipt also says the applicant still has a step to finish."""
    return bool(_find(sentences(subject) + sentences(strip_quoted(body)), [_INCOMPLETE]))


# --- Newsletters and social notifications -----------------------------------

ATS_DOMAINS = (
    "myworkday.com", "workday.com", "ashbyhq.com", "greenhouse.io", "greenhouse-mail.io", "lever.co",
    "smartrecruiters.com", "icims.com", "successfactors.com", "taleo.net", "eightfold.ai",
    "oraclecloud.com", "avature.net", "jobvite.com", "workablemail.com",
)
_SOCIAL_SENDERS = ("invitations@linkedin.com", "jobalerts-noreply@linkedin.com", "news@linkedin.com", "newsletters-noreply@linkedin.com")
_PERSONAL_APPLICATION = re.compile(
    r"\byour (?:\w+ ){0,3}?(?:application|candidacy)\b|\b(?:you applied|for applying|applying for the|to apply (?:for|to))\b|\byour interest in\b"
    r"|\byour (?:\w+ )?interview\b|\binterview with you\b"
)


def is_ats_sender(sender: str) -> bool:
    sender_l = str(sender or "").lower()
    return any(d in sender_l for d in ATS_DOMAINS) or "@workday." in sender_l


def is_bulk_mail(sender: str, subject: str, body: str, headers: dict[str, str] | None = None) -> bool:
    """Newsletters, alerts, and social invitations that merely mention a tracked employer."""
    headers = headers or {}
    sender_l = str(sender or "").lower()
    if any(s in sender_l for s in _SOCIAL_SENDERS):
        return True
    if is_ats_sender(sender) or "inmail" in sender_l:
        return False
    bulk = bool(headers.get("list-unsubscribe") or headers.get("list-id")) or bool(re.search(r"(?i)\bunsubscribe\b", str(body or "")))
    return bulk and not _PERSONAL_APPLICATION.search(norm(f"{subject} {strip_urls(body)}"))


# --- Matching a message to an application -----------------------------------

def has_strong_job_context(text: str) -> bool:
    text_n = norm(text)
    return any(p in text_n for p in (
        "application", "applied", "applying", "candidate", "interview", "recruiter", "recruiting",
        "talent acquisition", "hiring team", "hiring manager", "screening call", "assessment",
        "position at", "position with", "role at", "role with", "opportunity at",
    ))


def message_is_on_or_after_application(app: dict, msg_dt: datetime) -> bool:
    applied = app.get("date_applied")
    if not applied:
        return True
    try:
        return msg_dt.date() >= (applied.date() if hasattr(applied, "date") else applied)
    except Exception:
        return True


def _has_phrase(phrase_n: str, text_n: str) -> bool:
    return bool(phrase_n) and bool(re.search(rf"(?<![a-z0-9]){re.escape(phrase_n)}(?![a-z0-9])", text_n))


def company_identity_match(app: dict, subject: str, participants: str) -> bool:
    company = norm(app["company"])
    if _has_phrase(company, norm(participants)) or _has_phrase(company, norm(subject)):
        return True
    # "Acme-Digital" writing from acme.com.
    domains = re.findall(r"@(?:[\w-]+\.)*([\w-]+)\.[a-z]{2,}\b", str(participants or "").lower())
    if company and company.split()[0] in domains:
        return True
    compact = compact_norm(app["company"])
    return len(compact) >= 5 and compact in compact_norm(participants)


def requisition_match(app: dict, text: str, employer_named: bool) -> bool:
    """Whole-token match. Short numeric IDs such as 4821 also need the employer named."""
    runs = re.findall(r"[a-z]+|\d+", str(app.get("reqid") or "").lower())
    digits = "".join(r for r in runs if r.isdigit())
    if not digits:
        return False
    text_l = text.lower()
    full = r"[\s\-_#]*".join(map(re.escape, runs))
    found = re.search(rf"(?<![a-z0-9]){full}(?![a-z0-9])", text_l)
    if not found and len(digits) >= 6:
        found = re.search(rf"(?<!\d){digits}(?!\d)", text_l) if digits in runs else None
    return bool(found) and (len(digits) >= 6 or employer_named)


def names_other_requisition(app: dict, text: str) -> bool:
    """The message cites an ID of the same shape as this application's, but not this one."""
    match = re.fullmatch(r"([a-z]+)[\s\-_]*(\d{5,})", str(app.get("reqid") or "").strip().lower())
    if not match:
        return False
    prefix, digits = match.groups()
    cited = set(re.findall(rf"(?<![a-z0-9]){prefix}[\s\-_]*(\d{{{len(digits)}}})(?!\d)", text.lower()))
    return bool(cited) and digits not in cited


def application_score(app: dict, subject: str, body: str, participants: str, thread_id: str,
                      thread_map: dict, msg_dt: datetime) -> int:
    text = strip_urls(f"{subject} {strip_quoted(body)}")
    in_thread = thread_map.get(thread_id) == app["id"]
    if not in_thread and not message_is_on_or_after_application(app, msg_dt):
        return 0
    text_n = norm(text)
    role = norm(app["role"])
    employer = company_identity_match(app, subject, participants)
    job_context = has_strong_job_context(text)
    # A cited requisition or role outranks the thread: applicant systems reuse one
    # subject line for several applications, so Gmail can thread them together.
    if requisition_match(app, text, employer or _has_phrase(norm(app["company"]), text_n)):
        return 110
    if names_other_requisition(app, text):
        return 0
    if employer and _has_phrase(role, text_n) and job_context:
        return 105
    if in_thread:
        return 100
    # A parent company may write on an employer's behalf, so a long exact title is enough.
    if job_context and (_has_phrase(role, norm(subject)) or (len(role.split()) >= 5 and _has_phrase(role, text_n))):
        return 92
    if employer and job_context:
        return 80
    return 0


def choose_application(apps: list[dict], subject: str, body: str, participants: str, thread_id: str,
                       thread_map: dict, msg_dt: datetime) -> dict | None:
    scored = sorted(
        ((application_score(a, subject, body, participants, thread_id, thread_map, msg_dt), a) for a in apps),
        key=lambda x: x[0], reverse=True,
    )
    if scored and scored[0][0] >= 80:
        if len(scored) == 1 or scored[1][0] != scored[0][0]:
            return scored[0][1]
        return None
    text_n = norm(strip_urls(f"{subject} {strip_quoted(body)}"))
    if has_strong_job_context(text_n):
        matches = [a for a in apps if message_is_on_or_after_application(a, msg_dt)
                   and len(norm(a["role"]).split()) >= 3 and _has_phrase(norm(a["role"]), text_n)
                   and not names_other_requisition(a, text_n)]
        if len(matches) == 1:
            return matches[0]
    return None


# --- Status ------------------------------------------------------------------

PRE_APPLIED = {"", "Qualified", "Prepared", "Resume Created", "Application In Progress", "Ready for Review", "On Hold"}
ENDED = {"Rejected", "Offer", "Withdrawn", "Closed", "Skipped", "Do Not Reapply"}

INTERVIEWING = {"Interview", "Interviewing"}


def next_status(current: str, kind: str, incomplete: bool = False) -> str:
    """Status after an incoming message. Ended applications are never reopened by email."""
    current = str(current or "").strip()
    if kind == "Application Confirmation":
        promotable = (PRE_APPLIED - {"On Hold"}) | {"Recruiter Contact"}
        return "Applied" if current in promotable and not incomplete else current
    if kind in ("Recruiter Outreach", "Screening Request"):
        return "Recruiter Contact" if current in PRE_APPLIED else current
    if kind in INTERVIEW_KINDS:
        return current if current in ENDED | INTERVIEWING else "Interviewing"
    if kind == "Rejection":
        return current if current in {"Withdrawn", "Do Not Reapply"} else "Rejected"
    if kind == POSITION_CLOSED:
        return current if current in ENDED else "Closed"
    if kind == "Offer":
        return "Offer"
    if kind == "Withdrawal":
        return "Withdrawn"
    return current


def repaired_status(current: str, old_kind: str, remaining_kinds: list[str], has_date_applied: bool) -> str:
    """Status after a logged row's label was found wrong.

    Only undoes a status that row could have caused, and only when no other incoming
    row still supports it, so a status set by hand for other reasons is left alone.
    """
    caused = (
        (current in INTERVIEWING and old_kind in INTERVIEW_KINDS and not INTERVIEW_KINDS & set(remaining_kinds))
        or (current == "Rejected" and old_kind == "Rejection" and "Rejection" not in remaining_kinds)
        or (current == "Closed" and old_kind == POSITION_CLOSED and POSITION_CLOSED not in remaining_kinds)
        or (current == "Recruiter Contact" and old_kind in ("Recruiter Outreach", "Screening Request")
            and not {"Recruiter Outreach", "Screening Request"} & set(remaining_kinds))
    )
    if caused and (has_date_applied or "Application Confirmation" in remaining_kinds):
        return "Applied"
    return current


def id_fits_date(gmail_id: str, logged: Any) -> bool:
    """Gmail message IDs encode arrival time; a logged ID days away belongs to another email."""
    try:
        sent = datetime.fromtimestamp((int(str(gmail_id), 16) >> 20) / 1000)
        return abs(sent - logged.replace(tzinfo=None)) <= timedelta(days=1)
    except Exception:
        return True
