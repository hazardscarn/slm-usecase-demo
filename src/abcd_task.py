"""ABCD call-understanding task: labels, prompt, JSON schema, seeded split, metrics.

One call transcript -> {flow (10), intent (55), actions (30 booleans)}.
Shared by the baseline eval and the later SFT / GRPO notebooks so every stage uses identical data and scoring.
"""
import gzip
import json
import random
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "abcd" / "abcd_v1.1.json.gz"

# --------------------------------------------------------------------------- labels
FLOWS = {
    "product_defect": "refunds and returns of purchased items",
    "order_issue": "check the status of an order or change an order",
    "account_access": "username, password and two-factor authentication problems",
    "troubleshoot_site": "website problems: slow, search broken, credit card rejected, cart not updating",
    "manage_account": "subscription service added or removed, change of profile information, missing credit",
    "purchase_dispute": "bad price, out-of-stock items, promo codes, billing disputes",
    "shipping_issue": "check or change the shipment of an item",
    "subscription_inquiry": "billing and status of the premium subscription service",
    "single_item_query": "FAQ question about one clothing item: jeans, boots, shirt or jacket",
    "storewide_query": "FAQ question about store pricing, timing, membership or policies",
}

INTENTS = {  # flow -> {intent: definition}
    "product_defect": {
        "refund_initiate": "customer wants to start a refund",
        "refund_update": "customer wants to change the method or status of an existing refund",
        "refund_status": "customer asks about the status of a refund already requested",
        "return_stain": "customer wants to return an item because it is stained",
        "return_color": "customer wants to return an item because the color is wrong",
        "return_size": "customer wants to return an item because the size is wrong",
    },
    "order_issue": {
        "status_mystery_fee": "customer asks about an unexpected or unknown fee on an order",
        "status_delivery_time": "customer asks when the order will be delivered (date or time)",
        "status_payment_method": "customer asks about the payment method used on an order",
        "status_quantity": "customer asks about the number of items in an order",
        "manage_upgrade": "customer wants to upgrade an existing order",
        "manage_downgrade": "customer wants to downgrade an existing order",
        "manage_create": "customer wants to add an item to an order or create a new order",
        "manage_cancel": "customer wants to cancel an order",
    },
    "account_access": {
        "recover_username": "customer forgot their username",
        "recover_password": "customer forgot their password",
        "reset_2fa": "customer needs two-factor authentication reset",
    },
    "troubleshoot_site": {
        "site_credit_card_error": "credit card is rejected or invalid on the website",
        "site_cart_not_updating": "shopping cart is not updating",
        "site_search_not_working": "website search does not return results",
        "site_slow": "website is too slow",
    },
    "manage_account": {
        "status_service_added": "customer asks about or disputes a service added to the account",
        "status_service_removed": "customer asks about or disputes a service removed from the account",
        "status_shipping_question": "customer has a shipping question related to their account",
        "status_credit_missing": "customer says a promised credit is missing from the account",
        "manage_change_address": "customer wants to change the address on the account",
        "manage_change_name": "customer wants to change the name on the account",
        "manage_change_phone": "customer wants to change the phone number on the account",
        "manage_payment_method": "customer wants to change the payment method on the account",
    },
    "purchase_dispute": {
        "bad_price_competitor": "customer says a competitor sells the item cheaper and wants a better price",
        "bad_price_yesterday": "customer says the item was cheaper yesterday",
        "out_of_stock_general": "customer complains that many items are out of stock",
        "out_of_stock_one_item": "customer complains that one specific item is out of stock",
        "promo_code_invalid": "customer's promo code is invalid",
        "promo_code_out_of_date": "customer's promo code has expired",
        "mistimed_billing_already_returned": "customer was billed for an item they already returned",
        "mistimed_billing_never_bought": "customer was billed for an item they never bought",
    },
    "shipping_issue": {
        "shipping_status": "customer asks where their shipment is",
        "shipping_manage": "customer wants to change how or where an order ships",
        "shipping_missing_item": "an item is missing from the shipment",
        "shipping_cost": "customer asks about or disputes shipping cost",
    },
    "subscription_inquiry": {
        "status_active": "customer asks whether their subscription is active",
        "status_due_amount": "customer asks how much is due on their subscription",
        "status_due_date": "customer asks when the subscription payment is due",
        "manage_pay_bill": "customer wants to pay the subscription bill",
        "manage_extension": "customer wants more time to pay the subscription",
        "manage_dispute_bill": "customer disputes a subscription bill",
    },
    "single_item_query": {
        "boots_faq": "FAQ question about boots",
        "shirt_faq": "FAQ question about shirts",
        "jeans_faq": "FAQ question about jeans",
        "jacket_faq": "FAQ question about jackets",
    },
    "storewide_query": {
        "pricing_faq": "FAQ question about pricing",
        "membership_faq": "FAQ question about membership benefits",
        "timing_faq": "FAQ question about timing, such as shipping or delivery times",
        "policy_faq": "FAQ question about store policies",
    },
}

ACTIONS = {  # raw ABCD action name (hyphenated) -> definition. true = the agent performed it during the call
    "pull-up-account": "agent pulled up the customer's account by name or account ID",
    "verify-identity": "agent verified the customer's identity (name, account ID, order ID, zip, phone or email)",
    "ask-the-oracle": "agent queried the oracle / knowledge base for a yes-no decision (for example whether the company made an error)",
    "validate-purchase": "agent validated that the customer's purchase exists (username, email, order ID)",
    "make-password": "agent generated a new password after checking a PIN or security answer",
    "promo-code": "agent issued a promo code or credit to the account",
    "subscription-status": "agent looked up the subscription status, amount due or due date",
    "offer-refund": "agent offered a refund amount",
    "make-purchase": "agent added an item to the order or made a purchase",
    "record-reason": "agent recorded a reason or refund method",
    "enter-details": "agent entered additional details (address, account ID, amount)",
    "shipping-status": "agent checked or updated the shipping status",
    "update-order": "agent updated the order (change method, return option, cancel shipment)",
    "update-account": "agent updated the account (extend subscription, remove service, change info)",
    "send-link": "agent sent a link, for example security best practices",
    "notify-team": "agent notified an internal team or manager",
    "membership": "agent checked or recorded the customer's membership level",
    "search-faq": "agent opened the FAQ search",
    "try-again": "agent told the customer to try again, for example re-enter the credit card",
    "log-out-in": "agent told the customer to log out and log back in",
    "instructions": "agent gave troubleshooting instructions, for example clear cookies",
    "search-jeans": "agent searched the FAQ about jeans",
    "search-shirt": "agent searched the FAQ about shirts",
    "search-boots": "agent searched the FAQ about boots",
    "search-jacket": "agent searched the FAQ about jackets",
    "search-pricing": "agent searched the FAQ about pricing",
    "search-timing": "agent searched the FAQ about timing",
    "search-membership": "agent searched the FAQ about membership",
    "search-policy": "agent searched the FAQ about policies",
    "select-faq": "agent selected an FAQ answer for the customer",
}

FLOW_NAMES = list(FLOWS)
INTENT_FLOW = {i: f for f, d in INTENTS.items() for i in d}
INTENT_NAMES = list(INTENT_FLOW)
ACTION_NAMES = [a.replace("-", "_") for a in ACTIONS]

_RENAME = {  # raw ABCD subflow -> clearer name
    "cost": "shipping_cost", "manage": "shipping_manage", "missing": "shipping_missing_item",
    "status": "shipping_status", "credit_card": "site_credit_card_error",
    "search_results": "site_search_not_working", "shopping_cart": "site_cart_not_updating",
    "slow_speed": "site_slow", "status_questions": "status_active",
    "status_delivery_date": "status_delivery_time",  # 2 train rows, same intent as delivery_time
}


def intent_from_subflow(flow: str, sub: str) -> str:
    """Collapse the numbered FAQ variants (jacket_how_3, policy_2) to the 8 real intents, rename for clarity."""
    if flow == "single_item_query":
        return sub.split("_")[0] + "_faq"
    if flow == "storewide_query":
        return sub.split("_")[0] + "_faq"
    return _RENAME.get(sub, sub)


# --------------------------------------------------------------------------- data
def load_records():
    """All 10,042 ABCD conversations (original train+dev+test pooled) as flat dicts."""
    with gzip.open(RAW) as fh:
        raw = json.load(fh)
    who = {"agent": "Agent", "customer": "Customer", "action": "System"}
    recs = []
    for part in raw.values():
        for c in part:
            used = {t["targets"][2] for t in c["delexed"] if t["targets"][2]}
            flow, sub = c["scenario"]["flow"], c["scenario"]["subflow"]
            recs.append({
                "convo_id": c["convo_id"],
                "transcript": "\n".join(f"{who.get(s, s)}: {t}" for s, t in c["original"]),
                "flow": flow,
                "intent": intent_from_subflow(flow, sub),
                "actions": {a.replace("-", "_"): a in used for a in ACTIONS},
            })
    assert len({r["convo_id"] for r in recs}) == len(recs), "duplicate convo_id"
    assert all(r["intent"] in INTENT_FLOW and INTENT_FLOW[r["intent"]] == r["flow"] for r in recs)
    return sorted(recs, key=lambda r: r["convo_id"])


def split(recs, seed=42, test_n=500, val_frac=0.10):
    """Deterministic shuffle -> fixed 500-row test set, ~10% val, rest train (~85%)."""
    rng = random.Random(seed)
    idx = list(range(len(recs)))
    rng.shuffle(idx)
    n_val = round(len(recs) * val_frac)
    pick = lambda ids: [recs[i] for i in ids]
    return pick(idx[n_val + test_n:]), pick(idx[test_n:test_n + n_val]), pick(idx[:test_n])


# --------------------------------------------------------------------------- prompt + schema
def _defs():
    flows = "\n".join(f"- {k}: {v}" for k, v in FLOWS.items())
    intents = "\n".join(
        f"[{f}]\n" + "\n".join(f"- {i}: {d}" for i, d in ints.items()) for f, ints in INTENTS.items())
    actions = "\n".join(f"- {a.replace('-', '_')}: {d}" for a, d in ACTIONS.items())
    return flows, intents, actions


SYSTEM_PROMPT = """You analyse customer-service chat transcripts between an Agent and a Customer for an online clothing retailer. System lines record actions the agent performed in the support tool.

Read the transcript and return ONE JSON object with exactly these fields:
- "flow": the top-level category of the customer's request (one of the flows below).
- "intent": the customer's specific request (one of the intents below; it must belong to the chosen flow).
- "actions": an object with a boolean for every action below. true only if the agent performed that action during this conversation, as shown by System lines or by the agent clearly carrying it out; otherwise false.

FLOWS
{flows}

INTENTS (grouped by flow)
{intents}

ACTIONS
{actions}

Rules: choose exactly one flow and one intent; include all {n_actions} action keys; output JSON only, no explanation."""


def system_prompt():
    flows, intents, actions = _defs()
    return SYSTEM_PROMPT.format(flows=flows, intents=intents, actions=actions, n_actions=len(ACTIONS))


def messages(transcript: str):
    return [{"role": "system", "content": system_prompt()},
            {"role": "user", "content": f"Transcript:\n{transcript}"}]


SHORT_SYSTEM = "Extract the structured call information from this customer-service chat transcript as JSON."


def messages_short(transcript: str):
    """Generic one-line instruction, no label definitions: what the fine-tuned model is trained and tested with."""
    return [{"role": "system", "content": SHORT_SYSTEM},
            {"role": "user", "content": f"Transcript:\n{transcript}"}]


def json_schema():
    return {
        "type": "object",
        "properties": {
            "flow": {"type": "string", "enum": FLOW_NAMES},
            "intent": {"type": "string", "enum": INTENT_NAMES},
            "actions": {
                "type": "object",
                "properties": {a: {"type": "boolean"} for a in ACTION_NAMES},
                "required": ACTION_NAMES, "additionalProperties": False,
            },
        },
        "required": ["flow", "intent", "actions"], "additionalProperties": False,
    }


def target_json(rec) -> str:
    """Compact JSON in schema key order: identical to what constrained decoding emits (no whitespace)."""
    return json.dumps({"flow": rec["flow"], "intent": rec["intent"],
                       "actions": {a: rec["actions"][a] for a in ACTION_NAMES}}, separators=(",", ":"))


# --------------------------------------------------------------------------- scoring
def parse(text):
    try:
        o = json.loads(text)
        return {"flow": o["flow"], "intent": o["intent"], "actions": {a: bool(o["actions"][a]) for a in ACTION_NAMES}}
    except Exception:
        return None


def score(gold, pred):
    """gold/pred: lists of {'flow','intent','actions'}; pred entries may be None (unparseable = wrong)."""
    n = len(gold)
    ok = [p is not None for p in pred]
    flow = np.array([p is not None and p["flow"] == g["flow"] for g, p in zip(gold, pred)])
    intent = np.array([p is not None and p["intent"] == g["intent"] for g, p in zip(gold, pred)])
    consistent = np.array([p is not None and INTENT_FLOW.get(p["intent"]) == p["flow"] for p in pred])
    G = np.array([[g["actions"][a] for a in ACTION_NAMES] for g in gold], bool)
    P = np.array([[p["actions"][a] if p else False for a in ACTION_NAMES] for p in pred], bool)
    tp, fp, fn = (G & P).sum(0), (~G & P).sum(0), (G & ~P).sum(0)
    support = G.sum(0)
    acc = (G == P).mean(0)
    prec = np.divide(tp, tp + fp, out=np.zeros(len(acc)), where=(tp + fp) > 0)
    rec = np.divide(tp, tp + fn, out=np.zeros(len(acc)), where=(tp + fn) > 0)
    f1 = np.divide(2 * prec * rec, prec + rec, out=np.zeros(len(acc)), where=(prec + rec) > 0)
    w = support / support.sum()
    TP, FP, FN = tp.sum(), fp.sum(), fn.sum()  # pooled over all 30 flags and all calls
    micro_p, micro_r = TP / max(TP + FP, 1), TP / max(TP + FN, 1)
    per_flag = pd.DataFrame({"flag": ACTION_NAMES, "support": support, "accuracy": acc,
                             "precision": prec, "recall": rec, "f1": f1})
    summary = {
        "n": n, "parse_ok": float(np.mean(ok)),
        "flow_accuracy": float(flow.mean()), "intent_accuracy": float(intent.mean()),
        "intent_in_predicted_flow": float(consistent.mean()),
        "flags_overall_accuracy": float((G == P).mean()),     # pooled: every flag decision (calls x 30) counted once
        "flags_overall_precision": float(micro_p), "flags_overall_recall": float(micro_r),
        "flags_overall_f1": float(2 * micro_p * micro_r / max(micro_p + micro_r, 1e-9)),  # pooled over positives
        "flags_weighted_accuracy": float((acc * w).sum()),   # per-flag accuracy weighted by positives
        "flags_weighted_f1": float((f1 * w).sum()), "flags_macro_f1": float(f1.mean()),
        "all_flags_exact_match": float((G == P).all(1).mean()),
    }
    return summary, per_flag
