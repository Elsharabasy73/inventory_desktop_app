# -*- coding: utf-8 -*-
"""Live test: printer collection enrichment (SNMP + ARP)."""
import sys
sys.path.insert(0, r"D:\SCAD\ISLA\جرد\inventory_program\app")

import collector

raw = collector._run_ps(collector.PS_TEMPLATE)
print("printers on this PC:")
for pr in raw.get("printers") or []:
    print("  ", pr.get("name"), "| port:", pr.get("port"))
print("tcpip ports:", raw.get("printerPorts"))
print("pnp printer instances:", [p.get("inst") for p in (raw.get("printerPnp") or [])])

raw = collector.enrich_printers(raw)
print("enriched:")
for pr in raw.get("printers") or []:
    print("  ", pr.get("name"), "| ip:", pr.get("_ip"), "| snmp_model:", pr.get("_snmp_model"),
          "| snmp_serial:", pr.get("_snmp_serial"), "| pnp serial:", pr.get("_serial"), "| mac:", pr.get("_mac"))

data = collector.normalize(raw)
print("normalized printers:")
for p in data["printers"]:
    print("  ", {k: v for k, v in p.items() if not k.startswith("_")})
