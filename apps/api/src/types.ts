export type ApprovalStatus =
  | "estimate_choice"
  | "estimate_help_required"
  | "estimate_required"
  | "pending_finance"
  | "finance_approved"
  | "finance_rejected"
  | "withdrawn"
  | "platform_delivery_estimate"
  | "waiting_cyber_approval"
  | "firewall_request"
  | "ado_setup"
  | "monitoring_setup"
  | "delivered";

export type EstimateLine = {
  service: string;
  region: string;
  sku: string;
  quantity: number;
  unit: string;
  unitPrice: number;
  monthlyCost: number;
  currency: string;
  source: "azure-retail-prices" | "fallback-assumption" | "azure-pricing-calculator";
  meterName?: string;
  meterId?: string;
  productName?: string;
  skuName?: string;
  armSkuName?: string;
  unitOfMeasure?: string;
  effectiveStartDate?: string;
  tierMinimumUnits?: number;
  isPrimaryMeterRegion?: boolean;
  notes?: string;
};

export type EstimateSnapshot = {
  generatedAt: string;
  region: string;
  currency: string;
  monthlyTotal: number;
  lines: EstimateLine[];
  assumptions: string[];
};

export type AzureInfraRequest = {
  id: string;
  formbricksResponseId?: string;
  createdAt: string;
  updatedAt: string;
  status: ApprovalStatus;
  projectName: string;
  projectOwner: string;
  requesterName?: string;
  requesterEmail?: string;
  department: string;
  costCentreCode: string;
  urgency?: string;
  answers: Record<string, unknown>;
  estimate: EstimateSnapshot;
  financeDecision?: {
    decidedAt: string;
    decision: "approved" | "rejected";
    decidedBy?: string;
    comment?: string;
  };
  platformDelivery?: {
    updatedAt?: string;
    updatedBy?: string;
    deliveryEstimate?: string;
    expectedDeliveryDate?: string;
    notes?: string;
    cyberApprovalStatus?: "waiting" | "approved";
    firewallRequestStatus?: "not_required" | "requested" | "completed";
    adoStatus?: "not_required" | "setup_completed";
    monitoringStatus?: "not_required" | "completed";
    deliveredAt?: string;
  };
};
