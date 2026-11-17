"""Unit tests for the pure helpers in utils.addresses. No Outlook needed."""
import unittest

from outlook_desktop_mcp.utils.addresses import classify_direction, plan_recipients, split_addresses

OWN = {"jfeuerman@mba2026.hbs.edu", "Jake@heartland-gp.com"}


class ClassifyDirectionTests(unittest.TestCase):
    def test_own_address_means_sent_whatever_the_case(self):
        self.assertEqual(classify_direction("JFeuerman@mba2026.hbs.edu", "Feuerman, Jake", "megray", OWN), "sent")
        self.assertEqual(classify_direction("jake@heartland-gp.com", "", "earlgrayandsons.com", OWN), "sent")

    def test_person_as_sender_means_received(self):
        self.assertEqual(classify_direction("megray@earlgrayandsons.com", "Mike Gray", "earlgrayandsons.com", OWN), "received")
        self.assertEqual(classify_direction("/o=exchangelabs/cn=abc", "Lou Castelli", "castelli", OWN), "received")

    def test_someone_else_writing_to_the_person_means_copied(self):
        self.assertEqual(classify_direction("cphilbin@mba2026.hbs.edu", "Philbin, Chris", "earlgrayandsons.com", OWN), "copied")

    def test_blank_inputs_do_not_raise(self):
        self.assertEqual(classify_direction("", "", "x", set()), "copied")
        self.assertEqual(classify_direction(None, None, None, []), "copied")


CHRIS = {"name": "Philbin, Chris", "address": "cphilbin@mba2026.hbs.edu", "type": "to"}
STEVE = {"name": "Steve Foster", "address": "steve@example.com", "type": "to"}
ALEX = {"name": "Alex", "address": "alex@example.com", "type": "cc"}


class PlanRecipientsTests(unittest.TestCase):
    def test_split(self):
        self.assertEqual(split_addresses(" a@x.com; ;b@x.com ;"), ["a@x.com", "b@x.com"])
        self.assertEqual(split_addresses(""), [])

    def test_a_recipient_already_on_the_draft_is_moved_not_retyped(self):
        retype, remove, add = plan_recipients(
            [CHRIS, STEVE], {"to": ["steve@example.com"], "cc": ["CPhilbin@mba2026.hbs.edu"]})
        self.assertEqual(retype, {0: "cc"})
        self.assertEqual(remove, [])
        self.assertEqual(add, [])

    def test_a_field_not_given_is_left_alone(self):
        retype, remove, add = plan_recipients([CHRIS, STEVE, ALEX], {"to": ["new@example.com"]})
        self.assertEqual(retype, {})
        self.assertEqual(remove, [1, 0])  # highest first; Alex in CC stays
        self.assertEqual(add, [("new@example.com", "to")])

    def test_naming_someone_from_an_untouched_field_moves_them(self):
        retype, remove, add = plan_recipients([CHRIS, STEVE, ALEX], {"cc": ["cphilbin@mba2026.hbs.edu"]})
        self.assertEqual(retype, {0: "cc"})
        self.assertEqual(remove, [2])
        self.assertEqual(add, [])

    def test_matches_name_and_angle_bracket_forms(self):
        retype, remove, add = plan_recipients(
            [CHRIS, STEVE], {"to": ["Philbin, Chris"], "bcc": ["Steve <steve@example.com>"]})
        self.assertEqual(retype, {1: "bcc"})
        self.assertEqual((remove, add), ([], []))

    def test_the_same_address_twice_is_added_once_more_not_claimed_twice(self):
        retype, remove, add = plan_recipients([STEVE], {"to": ["steve@example.com"], "cc": ["steve@example.com"]})
        self.assertEqual((retype, remove), ({}, []))
        self.assertEqual(add, [("steve@example.com", "cc")])

    def test_an_unresolved_recipient_with_no_address_does_not_match_everything(self):
        blank = {"name": "", "address": "", "type": "to"}
        retype, remove, add = plan_recipients([blank], {"to": ["a@x.com"]})
        self.assertEqual((retype, remove, add), ({}, [0], [("a@x.com", "to")]))


if __name__ == "__main__":
    unittest.main()
