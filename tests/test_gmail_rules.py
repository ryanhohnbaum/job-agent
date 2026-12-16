"""Run from the folder above: python Tests/test_gmail_rules.py  (no mailbox or workbook needed)."""
import sys
import unittest
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "Scripts"), str(ROOT / "scripts")]

import gmail_rules as rules  # noqa: E402

NOW = datetime(2026, 1, 20, 9, 0)


def kind(body, subject="Your application", sender="jobs@example.com"):
    return rules.classify(subject, body, sender).kind


def app(app_id="A1", company="Acme", role="Director, Strategy Programs", reqid="", applied=datetime(2026, 1, 1)):
    return {"id": app_id, "company": company, "role": role, "reqid": reqid, "date_applied": applied}


def choose(apps, subject, body, sender="hr@acme.com", thread="t", threads=None):
    found = rules.choose_application(apps, subject, body, sender, thread, threads or {}, NOW)
    return found["id"] if found else None


class Classify(unittest.TestCase):
    def test_soft_rejections(self):
        for body in (
            "Thank you for applying. We decided to not move you forward in the process.",
            "Thank you for your application! We have made the decision to not move forward for your application.",
            "Thank you for your interest. While this one wasn’t a perfect match, keep checking our site.",
            "While your background isn’t as closely aligned to it as we would like, other roles may suit you.",
            "Our team has chosen to proceed with other candidates whose qualifications align more closely.",
            "Unfortunately we have decided to move forward with candidates whose experience is more closely aligned.",
            "We are moving forward with other applicants. You are no longer under consideration for this position.",
            "At this time, we have decided to proceed with other candidate(s).",
            "Unfortunately, our team did not select you for this role.",
            "We were impressed but have selected another candidate whose skills more closely align with the role.",
            "Unfortunately, we are looking for candidates with skills that are more closely aligned to the job.",
            "There was significant interest and we've decided not move forward with your application.",
            "Unfortunately, we do not believe that we have a position available that best matches your experience.",
            "Unfortunately, we won't be able to invite you to the next round of our hiring process.",
        ):
            self.assertEqual(kind(body), "Rejection", body)

    def test_hypothetical_rejection_is_a_receipt(self):
        for body in (
            "Thank you for taking the time to submit your application. If you see the job become inactive, the "
            "position is either no longer open, or you were not selected for the role.",
            "Thank you for applying. We will notify candidates who are no longer under consideration for this role.",
        ):
            self.assertEqual(kind(body), "Application Confirmation", body)

    def test_possible_interview_is_a_receipt(self):
        self.assertEqual(kind(
            "We received your application. Our recruiters will be reviewing your application and, if selected to "
            "move forward, don’t be surprised if you’re asked to complete a video interview."), "Application Confirmation")
        self.assertEqual(kind(
            "Thanks for applying! We can only move a select few applicants to a Recruiter Screen."), "Application Confirmation")

    def test_resume_review_is_a_receipt(self):
        self.assertEqual(kind("Thanks for your interest! Your resume will be reviewed by the team.", "Thanks"),
                         "Application Confirmation")

    def test_courtesy_wording_alone_never_rejects(self):
        self.assertEqual(kind("Join our Talent Community. We wish you the best of luck with your job search!", "Thank you for your interest"), "Follow-up")

    def test_surveys_and_profile_notices(self):
        self.assertTrue(rules.is_non_substantive_recruiting_email("Share Your Interview Feedback", "Talent acquisition team"))
        self.assertTrue(rules.is_non_substantive_recruiting_email("How was your Acme recruiting experience?", "recruiting team"))
        self.assertTrue(rules.is_administrative_account_email("Access your Acme applicant profile", "Talent Acquisition Team"))

    def test_closed_positions(self):
        self.assertEqual(kind("We appreciate you applying, however, we have filled the position."), rules.POSITION_CLOSED)
        self.assertEqual(kind("Thanks for applying. Unfortunately, we’re no longer hiring for this position."), rules.POSITION_CLOSED)

    def test_real_interview_requests(self):
        self.assertEqual(kind("Acme would like to schedule an interview with you!"), "Interview Invite")
        self.assertEqual(kind("Thank you for applying. Please select a time for your interview."), "Interview Invite")
        self.assertEqual(kind("Thank you for applying. I would like to schedule a screening call with you."), "Screening Request")

    def test_referral_is_not_recruiter_contact(self):
        self.assertEqual(kind("You have been referred for a career opportunity. Our recruiters will be reviewing your resume."), rules.REFERRAL)

    def test_quoted_history_is_ignored(self):
        self.assertEqual(kind("Happy to help.\n\nOn Mon, Jan 5, 2026 at 9:00 AM Pat <p@x.com> wrote:\n> We regret to inform you"), "Other")


class BulkMail(unittest.TestCase):
    def test_newsletters(self):
        self.assertTrue(rules.is_bulk_mail("News <news@paper.example>", "Rival takes aim at Acme", "A new assessment. Unsubscribe"))
        self.assertTrue(rules.is_bulk_mail("invitations@linkedin.com", "I want to connect", "Talent Acquisition at Acme"))

    def test_personal_mail_with_unsubscribe_footer(self):
        for sender, body in (
            ("acme@myworkday.com", "We regret to inform you. Unsubscribe"),
            ("notices@workday.acme.com", "We have decided to move forward with other candidates. Unsubscribe"),
            ("notices@acme.com", "Thank you for the effort you put into applying for the Director position. Unsubscribe"),
            ("no-reply@acme.com", "Thank you for your application to Acme! Unsubscribe"),
            ("hr@acme.com", "Acme would like to schedule an interview with you! Unsubscribe"),
        ):
            self.assertFalse(rules.is_bulk_mail(sender, "Acme", body), body)


class Matching(unittest.TestCase):
    def test_short_requisition_needs_the_employer(self):
        self.assertIsNone(choose([app(reqid="4821")], "Markets", "assessment 4821", "news@paper.example"))
        self.assertEqual(choose([app(reqid="4821")], "Update", "Your application 4821"), "A1")

    def test_digits_inside_links_do_not_match(self):
        self.assertIsNone(choose([app(reqid="REQ-20000002")], "News", "application https://x.example/20000002", "n@paper.example"))

    def test_requisition_outranks_thread(self):
        apps = [app("A1", reqid="REQ-20000001"), app("A2", role="Director, Operations Design", reqid="REQ-20000002")]
        self.assertEqual(choose(apps, "Your Application", "Director REQ-20000002", threads={"t": "A1"}), "A2")

    def test_other_requisition_at_same_employer_is_not_guessed(self):
        self.assertIsNone(choose([app(reqid="R7000001")], "Your application", "Your application for R7000002"))

    def test_shared_role_prefix_prefers_the_named_employer(self):
        apps = [app("A1", "Acme", "Director, AI Transformation"), app("A2", "Globex", "Director, AI Transformation & Enablement")]
        self.assertEqual(choose(apps, "Your application for Director, AI Transformation & Enablement at Globex", "", "hr@globex.com"), "A2")


    def test_employer_domain(self):
        self.assertEqual(choose([app(company="Acme-Digital")], "Thank you for applying", "your application", "jobs@mail.acme.com"), "A1")
        self.assertIsNone(choose([app(company="Acme-Digital")], "Thank you for applying", "your application", "jobs@other.com"))

    def test_parent_company_sender(self):
        apps = [app("A1", "Parent", "Head of Data"), app("A2", "Parent", "Head of Sales"),
                app("A3", "Subsidiary", "Executive Director, Medical Business Innovation")]
        self.assertEqual(choose(apps, "Thank you for your application",
                                "applying to Executive Director, Medical Business Innovation", "hr@parent.com"), "A3")


class Status(unittest.TestCase):
    def test_ended_applications_stay_ended(self):
        self.assertEqual(rules.next_status("Rejected", "Interview Invite"), "Rejected")
        self.assertEqual(rules.next_status("Closed", "Application Confirmation"), "Closed")

    def test_confirmation_follows_outreach(self):
        self.assertEqual(rules.next_status("Recruiter Contact", "Application Confirmation"), "Applied")
        self.assertEqual(rules.next_status("Qualified", "Application Confirmation", incomplete=True), "Qualified")

    def test_outcomes(self):
        self.assertEqual(rules.next_status("Interviewing", "Rejection"), "Rejected")
        self.assertEqual(rules.next_status("Applied", rules.POSITION_CLOSED), "Closed")
        self.assertEqual(rules.next_status("Applied", rules.REFERRAL), "Applied")

    def test_repair_only_undoes_what_the_label_caused(self):
        self.assertEqual(rules.repaired_status("Interviewing", "Assessment", ["Application Confirmation"], True), "Applied")
        self.assertEqual(rules.repaired_status("Interviewing", "Assessment", ["Interview Invite"], True), "Interviewing")
        self.assertEqual(rules.repaired_status("Interviewing", "Recruiter Outreach", [], True), "Interviewing")

    def test_message_id_date(self):
        gmail_id = "%x" % (int(NOW.timestamp() * 1000) << 20)
        self.assertTrue(rules.id_fits_date(gmail_id, NOW))
        self.assertFalse(rules.id_fits_date(gmail_id, datetime(2026, 1, 5)))


if __name__ == "__main__":
    unittest.main()
