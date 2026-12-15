/*
 * ╔══════════════════════════════════════════════════════════════════════════╗
 * ║ FILE: InputSkid.js                                                         ║
 * ╠══════════════════════════════════════════════════════════════════════════╣
 * ║ RESPONSIBILITY                                                             ║
 * ║ Represents one physical L/W/H group and assigns each item its share of     ║
 * ║ one pallet using input QTY for both shipping modes.                        ║
 * ║                                                                            ║
 * ║ WHY THIS FILE EXISTS                                                       ║
 * ║ Pallet fractions depend on physical merged L/W/H groups. Their boundaries  ║
 * ║ can differ from G.W., PO, store and truck groups.                           ║
 * ║                                                                            ║
 * ║ MAIN CLASSES / FUNCTIONS                                                   ║
 * ║ • InputSkid — Assigns shares before any duplicate items are combined.      ║
 * ║ • itemCount — Share calculations need the member count in one central      ║
 * ║ place.                                                                     ║
 * ║ • getPalletShareForItem — The template accepts at most three decimals,     ║
 * ║ but every physical group still needs to total exactly one pallet.          ║
 * ╚══════════════════════════════════════════════════════════════════════════╝
 */

import { ERROR_VALUE } from "../utils/importIssues";
import { allocateByQuantity } from "../utils/quantityAllocation";

/**
 * ┌──────────────────────────────────────────────────────────────────────────┐
 * │ CLASS: InputSkid                                                           │
 * └──────────────────────────────────────────────────────────────────────────┘
 *
 * Parameters
 *   • Constructor options for one physical dimension group.
 *
 * Returns
 *   • Instances used for LTL and FTL pallet calculations.
 *
 * Why / How
 *   Allocate once within the physical group so preview and export can add
 *   the same fractions even when a repeated item spans multiple pallets.
 */
export class InputSkid {
  /**
   * ┌──────────────────────────────────────────────────────────────────────────┐
   * │ CONSTRUCTOR: constructor                                                   │
   * └──────────────────────────────────────────────────────────────────────────┘
   *
   * Parameters
   *   • Source rows, dimensions, and items.
   *
   * Returns
   *   • A configured InputSkid instance.
   *
   * Why / How
   *   The physical grouping information should travel together instead of
   *   being recreated from raw Excel ranges later.
   *   It saves group boundaries, copied dimensions, and member items.
   */
  constructor({
    sourceStartRow,
    sourceEndRow,
    length,
    width,
    height,
    items,
  }) {
    this.sourceStartRow = sourceStartRow;
    this.sourceEndRow = sourceEndRow;
    this.length = length;
    this.width = width;
    this.height = height;
    this.items = items;

    const shares = allocateByQuantity(items, 1, 3);
    items.forEach((item, index) => {
      item.palletShare = shares?.[index] ?? ERROR_VALUE;
    });
  }

  /**
   * ┌──────────────────────────────────────────────────────────────────────────┐
   * │ GETTER: itemCount                                                          │
   * └──────────────────────────────────────────────────────────────────────────┘
   *
   * Parameters
   *   • None.
   *
   * Returns
   *   • Number of items in the skid group.
   *
   * Why / How
   *   Share calculations need the member count in one central place.
   *   It returns the number of items in this physical group.
   */
  get itemCount() {
    return this.items.length;
  }

  /**
   * ┌──────────────────────────────────────────────────────────────────────────┐
   * │ METHOD: getPalletShareForItem                                              │
   * └──────────────────────────────────────────────────────────────────────────┘
   *
   * Parameters
   *   • item: member item; decimalPlaces: allowed precision.
   *
   * Returns
   *   • That item's pallet/pallet-space share, or ERROR when the item is not
   *   • in the group.
   *
   * Why / How
   *   Both templates use the precomputed three-decimal allocation. Other
   *   precisions must start from the original QTY values.
   */
  getPalletShareForItem(item, decimalPlaces = 3) {
    const itemIndex = this.items.indexOf(item);

    if (itemIndex < 0) return ERROR_VALUE;
    if (decimalPlaces === 3) return item.palletShare;
    return allocateByQuantity(this.items, 1, decimalPlaces)?.[itemIndex] ?? ERROR_VALUE;
  }
}
