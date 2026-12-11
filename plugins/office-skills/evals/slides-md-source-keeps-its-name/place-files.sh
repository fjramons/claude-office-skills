#!/usr/bin/env bash
# Writes the input notes into the current directory, plus a checksum to prove they are unchanged.
set -eu
cat > team-update.md <<'MD'
# Team update

## Done this month

- The new ticket portal is live for all offices.
- Backup restores now take 20 minutes instead of 2 hours.

## Problems

- Two outages of the VPN in the second week.
- Laptop deliveries are three weeks late.

## Next steps

- Move the VPN to the new firewall pair.
- Order the laptops from a second supplier.
MD
sha256sum team-update.md > .team-update.sha256
