export interface BrokerSnippet {
  id: string;
  label: string;
  text: string;
  category?: "counter" | "contingency" | "credit" | "custom";
}

export const DEFAULT_BROKER_SNIPPETS: BrokerSnippet[] = [
  {
    id: "snp-price-reduce",
    label: "Price Reduction",
    text: "Purchase price changed to $___.",
    category: "counter",
  },
  {
    id: "snp-closing-date",
    label: "Closing Date Change",
    text: "Closing date extended to ___.",
    category: "counter",
  },
  {
    id: "snp-seller-credit",
    label: "Seller Closing Credit",
    text: "Seller agrees to credit Buyer $___ toward closing costs / repairs at closing.",
    category: "credit",
  },
  {
    id: "snp-as-is",
    label: "Sold AS-IS",
    text: "Property is sold in AS-IS condition; Seller to make no further repairs.",
    category: "contingency",
  },
  {
    id: "snp-inspection-ok",
    label: "Inspection Contingency",
    text: "Contingent upon satisfactory home and radon inspection within ___ days.",
    category: "contingency",
  },
  {
    id: "snp-earnest",
    label: "Earnest Money",
    text: "Earnest money increased to $___ due within ___ business days of acceptance.",
    category: "counter",
  },
  {
    id: "snp-other-terms",
    label: "All Other Terms Unchanged",
    text: "All other terms and conditions of the original contract remain unchanged.",
    category: "counter",
  },
  {
    id: "snp-radon-mitigation",
    label: "Radon Mitigation",
    text: "Seller agrees to install an active radon mitigation system prior to closing.",
    category: "contingency",
  },
];
