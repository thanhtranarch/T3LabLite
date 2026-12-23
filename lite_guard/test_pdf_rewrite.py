#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pdf_post.rewrite_content: only operators that change nothing may go."""
import random
import unittest

import pdf_samples
from Services import pdf_post as P


def rewrite(text, tol=0.0):
    return P.rewrite_content(text.encode('latin-1'), tol)[0].decode('latin-1').split()


class Rewrite(unittest.TestCase):
    def test_repeated_state_goes_and_changed_state_stays(self):
        self.assertEqual(rewrite('1 w 1 w 0 0 m 1 1 l S 1 w 2 w 0 0 m 1 1 l S'),
                         '1 w 0 0 m 1 1 l S 2 w 0 0 m 1 1 l S'.split())

    def test_restore_brings_the_old_value_back(self):
        text = '1 w q 2 w 0 0 m 1 1 l S Q 1 w 2 w 0 0 m 1 1 l S'
        self.assertEqual(rewrite(text), '1 w q 2 w 0 0 m 1 1 l S Q 2 w 0 0 m 1 1 l S'.split())

    def test_state_is_forgotten_after_an_operator_that_may_change_it(self):
        for op in ('/GS0 gs', '/CS0 cs', '/P0 scn'):
            text = '1 w {} 1 w 0 0 m 1 1 l S'.format(op)
            self.assertEqual(rewrite(text), text.split(), op)

    def test_nothing_is_dropped_inside_a_path_or_a_text_object(self):
        for text in ('1 w 0 0 m 1 w 1 1 l S', '1 w BT 1 w (a) Tj ET'):
            self.assertEqual(rewrite(text), text.split())

    def test_strings_arrays_and_inline_images_are_copied_byte_for_byte(self):
        image = b'BI /W 2 /H 2 /BPC 8 /CS /G ID \x00 S\xff EI'
        data = b'BT [(a \\) 1 w) -20 <0041>] TJ (nested (1 w) x) Tj ET\n' + image + b'\n0 0 m 1 1 l S'
        try:
            out = P.rewrite_content(data)[0]
        except ValueError:
            return                              # refusing is safe: Revit's stream is kept
        for piece in (b'[(a \\) 1 w) -20 <0041>] TJ', b'(nested (1 w) x) Tj', image):
            self.assertIn(piece, out)

    def test_broken_streams_are_refused(self):
        for bad in (b'(never closed', b'<< /A 1'):
            with self.assertRaises(ValueError):
                P.rewrite_content(bad)

    def test_random_streams_draw_the_same(self):
        rnd = random.Random(7)
        pieces = ['1 w', '2 w', '0 0 0 RG', '1 0 0 RG', '0 g', '1 g', '1 J', '[] 0 d', '[3 2] 0 d',
                  'q', 'Q', '1 0 0 1 5 5 cm', '/GS1 gs', '0 0 m 5 5 l S', '1 2 3 4 re f',
                  'BT /F1 9 Tf (x) Tj ET']
        for _ in range(300):
            data = '\n'.join(rnd.choice(pieces) for _ in range(60)).encode()
            out = P.rewrite_content(data)[0]
            self.assertEqual(P.fingerprint(data), P.fingerprint(out))
            self.assertLessEqual(len(out), len(data) + 1)

    def test_the_judge_sees_real_changes(self):
        base = P.fingerprint(b'1 w 0 0 m 1 1 l S')
        for other in (b'2 w 0 0 m 1 1 l S', b'1 w 0 0 m 1 2 l S', b'1 w 0 0 m 1 1 l f'):
            self.assertNotEqual(base, P.fingerprint(other))

    def test_rounding_is_off_by_default_and_bounded_when_on(self):
        text = '10.123456 20.654321 m 30.111111 40.999999 l S'
        self.assertEqual(P.ROUND_DEFAULT_PT, 0.0)
        self.assertEqual(rewrite(text), text.split())
        old, new = text.split(), rewrite(text, 0.001)
        for a, b in zip(old, new):
            if a[0].isdigit():
                self.assertLessEqual(abs(float(a) - float(b)), 0.0005 + 1e-9)
        self.assertLess(len(' '.join(new)), len(text))
        # Under a 100x matrix the same step needs two more decimals.
        self.assertIn('10.12346', rewrite('100 0 0 100 0 0 cm ' + text, 0.001))


if __name__ == '__main__':
    unittest.main()
