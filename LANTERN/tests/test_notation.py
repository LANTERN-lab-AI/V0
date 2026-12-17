import unittest
from notation import zero_notation, has_ne, ZERO_POLICIES


class NotationTests(unittest.TestCase):
    def test_policies(self):
        self.assertEqual(ZERO_POLICIES, ('Never', 'Source_NO', 'Source_notation', 'Source_notation_NE'))
        for note, no, notation in [('NO', True, True), ('IE,NA,NO', False, True), ('NA', False, True),
                                   ('IE', False, True), (' NA , NO ', False, True), ('NE,NO', False, False),
                                   ('NE', False, False), ('', False, False), (None, False, False),
                                   (0.0, False, False), ('NO,', False, False), ('C', False, False)]:
            with self.subTest(note=note):
                self.assertEqual(zero_notation(note, 'Source_NO'), no)
                self.assertEqual(zero_notation(note, 'Source_notation'), notation)
                self.assertFalse(zero_notation(note, 'Never'))
        for note, ne in [('NE', True), ('IE,NE,NO', True), ('NE,NO', True), ('IE,NA,NO', False), ('X', False), ('', False)]:
            with self.subTest(note=note):
                self.assertEqual(zero_notation(note, 'Source_notation_NE'), ne or note == 'IE,NA,NO')
                self.assertEqual(has_ne(note), ne)


if __name__ == '__main__':
    unittest.main()
