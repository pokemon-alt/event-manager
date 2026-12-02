'use strict';

(() => {
  const normalized = value => String(value ?? '').normalize('NFKC').trim().replace(/\s+/g, ' ').toLowerCase();
  const cleanupItemKey = win => JSON.stringify([normalized(win.retailer), normalized(win.title)]);
  const count = (counts, key) => counts.get(key) || 0;
  const increment = (counts, key) => counts.set(key, count(counts, key) + 1);

  function allocateCleanupAddresses({wins, pool = [], allAddresses = pool, previous = new Map(), limit = 3,
                                     basis = 'address', slot = address => address.id, item = cleanupItemKey}) {
    const cap = Number.isInteger(limit) && limit >= 1 && limit <= 100 ? limit : 3;
    const addresses = new Map();
    for (const address of allAddresses) {
      if (address.active === false || address.parcelMissing) continue;
      const physical = slot(address) || address.id;
      const owner = basis === 'person' ? address.personId || physical : physical;
      addresses.set(address.id, {address, physical, owner});
    }
    const eligible = new Map();
    for (const address of pool) {
      if (addresses.has(address.id)) eligible.set(address.id, addresses.get(address.id));
    }

    const assignments = new Map(wins.map(win => [win.id, undefined]));
    const reasons = new Map();
    const byItem = new Map();
    let overflow = 0;
    for (const win of wins) {
      const key = item(win);
      if (!byItem.has(key)) byItem.set(key, []);
      byItem.get(key).push(win);
    }

    for (const group of byItem.values()) {
      const physicalCounts = new Map(), ownerCounts = new Map(), addressCounts = new Map();
      const hasCapacity = destination => count(physicalCounts, destination.physical) < cap;
      const assign = (win, destination) => {
        assignments.set(win.id, destination.address);
        increment(physicalCounts, destination.physical);
        increment(ownerCounts, destination.owner);
        increment(addressCounts, destination.address.id);
      };
      const overLimit = win => {
        reasons.set(win.id, 'limit');
        overflow += 1;
      };
      const automatic = [];
      // Explicit destinations get first use of capacity. An over-limit choice stays visible as unassigned.
      for (const win of group) {
        if (!Object.hasOwn(win, 'addressId')) {
          automatic.push(win);
        } else if (win.addressId === null) {
          reasons.set(win.id, 'unassigned');
        } else {
          const destination = addresses.get(win.addressId);
          if (!destination) reasons.set(win.id, 'unavailable');
          else if (!hasCapacity(destination)) overLimit(win);
          else assign(win, destination);
        }
      }

      const priorClaims = new Map();
      for (const win of automatic) {
        const prior = previous.get(win.id);
        if (eligible.has(prior)) increment(priorClaims, prior);
      }
      for (const win of automatic) {
        if (!eligible.size) {
          reasons.set(win.id, 'unavailable');
          continue;
        }
        const prior = previous.get(win.id);
        if (priorClaims.has(prior)) priorClaims.set(prior, priorClaims.get(prior) - 1);
        let preferred;
        for (const destination of eligible.values()) {
          if (!hasCapacity(destination)) continue;
          // Balance first. On ties, keep this winner's prior address or leave room for a later winner to retain theirs.
          const difference = preferred && (
            count(ownerCounts, destination.owner) - count(ownerCounts, preferred.owner) ||
            count(physicalCounts, destination.physical) - count(physicalCounts, preferred.physical) ||
            count(addressCounts, destination.address.id) - count(addressCounts, preferred.address.id) ||
            Number(preferred.address.id === prior) - Number(destination.address.id === prior) ||
            count(priorClaims, destination.address.id) - count(priorClaims, preferred.address.id)
          );
          if (!preferred || difference < 0) preferred = destination;
        }
        if (preferred) assign(win, preferred);
        else overLimit(win);
      }
    }
    return {assignments, overflow, reasons};
  }

  if (typeof module === 'object' && module.exports) {
    module.exports = {allocateCleanupAddresses, cleanupItemKey};
  } else {
    window.allocateCleanupAddresses = allocateCleanupAddresses;
  }
})();
