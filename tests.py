from django.test import TestCase
from django.test import override_settings
from rest_framework.test import APIRequestFactory, force_authenticate
from types import SimpleNamespace
from unittest.mock import patch

from . import views


class PayUApiTests(TestCase):
    def setUp(self):
        self.factory = APIRequestFactory()
        self.staff_user = SimpleNamespace(is_staff=True, is_authenticated=True)
        self.non_staff_user = SimpleNamespace(is_staff=False, is_authenticated=True)

    def authenticated_request(self, user, method, path, data=None):
        request_method = getattr(self.factory, method)
        if method == "post":
            request = request_method(path, data=data, format="json")
        else:
            request = request_method(path, data=data)
        force_authenticate(request, user=user)
        return request

    @override_settings(
        PAYU_KEY="merchant-key",
        PAYU_SALT="merchant-salt",
        PAYU_POSTSERVICE_URL="https://test.payu.in/merchant/postservice.php?form=2",
    )
    @patch("register.views.requests.post")
    def test_lists_transactions_from_payu(self, post):
        post.return_value.json.return_value = {
            "status": 1,
            "msg": "Transaction Fetched Successfully",
            "Transaction_details": [{"mihpayupid": "123"}],
        }

        request = self.authenticated_request(
            self.staff_user,
            "get",
            "/api/payu/transactions/?start_date=2026-10-01&end_date=2026-10-02&page=2",
        )
        response = views.payu_transactions(request)

        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.data["transactions"], [{"mihpayupid": "123"}])
        post.assert_called_once()
        self.assertEqual(post.call_args.kwargs["data"]["command"], "get_Transaction_Details")
        self.assertEqual(post.call_args.kwargs["data"]["var3"], "2")
        self.assertEqual(post.call_args.kwargs["timeout"], 20)

    def test_transaction_list_is_staff_only(self):
        request = self.authenticated_request(
            self.non_staff_user,
            "get",
            "/api/payu/transactions/?start_date=2026-10-01&end_date=2026-10-02",
        )
        response = views.payu_transactions(request)

        self.assertEqual(response.status_code, 403)

    @override_settings(
        PAYU_KEY="merchant-key",
        PAYU_SALT="merchant-salt",
        PAYU_POSTSERVICE_URL="https://test.payu.in/merchant/postservice.php?form=2",
        PAYU_REFUND_CALLBACK_URL="https://example.com/payu/refund-callback/",
    )
    @patch("register.views.requests.post")
    def test_requests_partial_refund_from_payu(self, post):
        post.return_value.json.return_value = {
            "status": 1,
            "msg": "Refund Request Queued",
            "request_id": "456",
        }

        request = self.authenticated_request(
            self.staff_user,
            "post",
            "/api/payu/refund/",
            {"mihpayid": "123", "refund_token": "refund123", "amount": "12.50"},
        )
        response = views.payu_refund(request)

        self.assertEqual(response.status_code, 202)
        self.assertEqual(response.data["refund_token"], "refund123")
        data = post.call_args.kwargs["data"]
        self.assertEqual(data["var1"], "123")
        self.assertEqual(data["var2"], "refund123")
        self.assertEqual(data["var3"], "12.50")
        self.assertEqual(data["var5"], "https://example.com/payu/refund-callback/")

    @override_settings(PAYU_REFUND_CALLBACK_URL="")
    @patch("register.views.requests.post")
    def test_refund_requires_configured_callback_url(self, post):
        request = self.authenticated_request(
            self.staff_user,
            "post",
            "/api/payu/refund/",
            {"mihpayid": "123", "refund_token": "refund123", "amount": "12.50"},
        )
        response = views.payu_refund(request)

        self.assertEqual(response.status_code, 503)
        post.assert_not_called()

    @override_settings(PAYU_REFUND_CALLBACK_URL="https://example.com/payu/refund-callback/")
    @patch("register.views.requests.post")
    def test_rejects_invalid_refund_amount(self, post):
        request = self.authenticated_request(
            self.staff_user,
            "post",
            "/api/payu/refund/",
            {"mihpayid": "123", "refund_token": "refund123", "amount": "12.501"},
        )
        response = views.payu_refund(request)

        self.assertEqual(response.status_code, 400)
        post.assert_not_called()
