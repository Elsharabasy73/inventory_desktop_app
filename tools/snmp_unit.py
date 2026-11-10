# -*- coding: utf-8 -*-
"""Unit-test collector.snmp_get against a minimal local SNMP agent."""
import socket
import sys
import threading
import time

sys.path.insert(0, r"D:\SCAD\ISLA\جرد\inventory_program\app")
import collector
from collector import _ber_tlv, _ber_oid


def decode_oid(payload):
    first = payload[0]
    out = [first // 40, first % 40]
    i = 1
    while i < len(payload):
        if payload[i] & 0x80:
            acc = 0
            while i < len(payload) and payload[i] & 0x80:
                acc = (acc << 7) | (payload[i] & 0x7F)
                i += 1
            acc = (acc << 7) | (payload[i] & 0x7F)
            i += 1
        else:
            acc = payload[i]
            i += 1
        out.append(acc)
    return ".".join(map(str, out))


def tlv(buf, i):
    tag = buf[i]
    l = buf[i + 1]
    if l & 0x80:
        n = l & 0x7F
        ln = int.from_bytes(buf[i + 2:i + 2 + n], "big")
        val = buf[i + 2 + n:i + 2 + n + ln]
        nxt = i + 2 + n + ln
    else:
        val = buf[i + 2:i + 2 + l]
        nxt = i + 2 + l
    return tag, val, nxt


VALS = {
    "1.3.6.1.2.1.25.3.2.1.3.1": b"HP Color LaserJet M455dn",
    "1.3.6.1.2.1.43.5.1.1.17.1": b"CNB4T88Z9P",
    "1.3.6.1.2.1.2.2.1.6.1": bytes.fromhex("AABBCCDDEEFF"),
}


PORT = 16161


def agent(stop):
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    sock.bind(("127.0.0.1", PORT))
    sock.settimeout(0.3)
    while not stop.is_set():
        try:
            data, addr = sock.recvfrom(8192)
            print("[agent] got", len(data), "bytes")
        except socket.timeout:
            continue
        try:
            _top, payload, _n = tlv(data, 0)    # outer SEQUENCE
            i = 0
            _ver, _v2, i = tlv(payload, i)      # version INTEGER
            _comm, _c2, i = tlv(payload, i)     # community OCTET STRING
            ptag, pdu, _ = tlv(payload, i)
            assert ptag == 0xA0, "expected GET"
            p = 0
            _req, _, p = tlv(pdu, p)
            _err, _, p = tlv(pdu, p)
            _idx, _, p = tlv(pdu, p)
            _vbl_tag, vblval, _p = tlv(pdu, p)
            pairs = []
            q = 0
            while q < len(vblval):
                tag = vblval[q]
                l = vblval[q + 1]
                vb = vblval[q + 2:q + 2 + l]
                q += 2 + l
                if tag != 0x30:
                    break
                _ot, ov, i3 = tlv(vb, 0)
                _vt, vv, _i4 = tlv(vb, i3)
                oid = decode_oid(ov)
                if oid in VALS:
                    pairs.append((oid, VALS[oid]))
        except Exception as e:
            import traceback
            traceback.print_exc()
            pairs = []
            print("[agent] parse fail:", e)
        else:
            print("[agent] parsed OIDs:", list(p for o, _v in pairs))
        if not pairs:
            print("[agent] no known OIDs in request")
        vbs = b"".join(_ber_tlv(0x30, _ber_oid(o) + _ber_tlv(0x04, v))
                       for o, v in pairs)
        resp = _ber_tlv(0x30,
                        _ber_tlv(0x02, b"\x00") +
                        _ber_tlv(0x04, b"public") +
                        _ber_tlv(0xA2,
                                 _ber_tlv(0x02, b"\x07") +
                                 _ber_tlv(0x02, b"\x00") +
                                 _ber_tlv(0x02, b"\x00") +
                                 _ber_tlv(0x30, vbs)))
        try:
            sock.sendto(resp, addr)
        except OSError:
            pass


stop = threading.Event()
th = threading.Thread(target=agent, args=(stop,), daemon=True)
th.start()
time.sleep(0.3)

res = collector.snmp_get("127.0.0.1", list(collector.SNMP_OIDS.values()),
                         timeout=1, retries=1, port=PORT)
print("snmp_get result:", res)
assert "1.3.6.1.2.1.25.3.2.1.3.1" in res and res["1.3.6.1.2.1.25.3.2.1.3.1"] == "HP Color LaserJet M455dn", res
assert res["1.3.6.1.2.1.43.5.1.1.17.1"] == "CNB4T88Z9P"
print("SNMP decode/encode OK")

# timeout path: ask an unreachable agent port
res2 = collector.snmp_get("127.0.0.1", list(collector.SNMP_OIDS.values()),
                          timeout=0.3, retries=1, port=16162)
assert res2 == {}
stop.set()
print("ALL SNMP TESTS OK")
