# ============================================
# File: D:\surendrabhai\exportimport_invoice_app\smb\formatter\validators.py
# Purpose: Strong password policy (upper+lower+digit+special)
# ============================================

import re
from django.core.exceptions import ValidationError
from django.utils.translation import gettext as _

class ComplexPasswordValidator:
    pattern = re.compile(r"^(?=.*[a-z])(?=.*[A-Z])(?=.*\d)(?=.*[#@\$%^&+=!?]).{8,}$")

    def validate(self, password, user=None):
        if not self.pattern.match(password or ""):
            raise ValidationError(
                _("Password must have at least 8 characters including upper, lower, digit and special (#@% etc)."),
                code="password_no_complex",
            )

    def get_help_text(self):
        return _("Your password must include upper, lower, digit and special characters (min 8 chars).")
