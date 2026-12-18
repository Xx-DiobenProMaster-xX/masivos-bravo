import unittest

from gmail_sender_guard import _comprobar_direccion

CUENTA = "dioben.araujo@gobravo.com.co"
ALIAS = "estructurados@gobravo.com.co"


class TestRemitenteSeguro(unittest.TestCase):
    def test_dioben_con_alias_verificado(self):
        self.assertEqual(
            _comprobar_direccion(
                CUENTA, ALIAS,
                {"email": CUENTA, "email_verified": True},
                [{"sendAsEmail": ALIAS, "verificationStatus": "accepted"}],
            ), CUENTA
        )

    def test_rechaza_cuenta_de_roberto(self):
        with self.assertRaises(RuntimeError):
            _comprobar_direccion(
                CUENTA, ALIAS,
                {"email": "roberto.chapman@gobravo.com.co", "email_verified": True},
                [{"sendAsEmail": ALIAS, "verificationStatus": "accepted"}],
            )

    def test_rechaza_alias_no_verificado(self):
        with self.assertRaises(RuntimeError):
            _comprobar_direccion(
                CUENTA, ALIAS,
                {"email": CUENTA, "email_verified": True},
                [{"sendAsEmail": ALIAS, "verificationStatus": "pending"}],
            )

    def test_rechaza_alias_ausente(self):
        with self.assertRaises(RuntimeError):
            _comprobar_direccion(
                CUENTA, ALIAS,
                {"email": CUENTA, "email_verified": True},
                [],
            )


if __name__ == "__main__":
    unittest.main()
