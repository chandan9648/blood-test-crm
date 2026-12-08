export type UserRole = "admin" | "manager";
export type CRMUser = { uid: string; name: string; email: string; role: UserRole; active?: boolean };
export type Client = {
  id: string; clientName: string; mobile: string; managerUid: string; managerName: string;
  agentId?: string; agentName?: string; package?: string;
  nonServiceable: boolean; dob?: string; email?: string; pinCode: string; familyMembers?: FamilyMember[]; callStatus: string; feedback: string;
  createdAt?: string; updatedAt?: string;
};
export type FamilyMember = { id: string; name: string; dob: string; mobile: string; email: string; relation: string; createdAt: string };
export const RELATIONS = ["Spouse", "Father", "Mother", "Son", "Daughter", "Brother", "Sister", "Grandfather", "Grandmother", "Father-in-law", "Mother-in-law", "Other"];
export type Agent = {
  id: string; name: string; mobile: string; email?: string; area?: string; notes?: string;
  active: boolean; createdAt?: string; updatedAt?: string;
};
export type BookingStatus = "Pending" | "Scheduled" | "Completed" | "Cancelled" | "Rescheduled";
export type TestType = "Blood Test" | "Tele GP";
export type TestBooking = {
  id: string; clientId: string; clientName: string; testType?: TestType; testName: string; bookingDate: string;
  bookingTime: string; testDate: string; testTime: string; completionDate: string;
  completionTime: string; status: BookingStatus; testDone: boolean; platform: string;
  feedback: string; createdBy: string; createdAt?: string; updatedAt?: string;
};

export const PLATFORMS = ["HealthAssure", "Practo"];

export const PACKAGES = ["CBC", "Package 1", "Package 2", "Package 3", "Package 4", "Package 5"];

export const CALL_STATUSES = ["Answered", "Not Answered", "Busy", "Call back", "Not reachable", "Not interested"];
/** Maps legacy short codes ("A", "N/A", …) to the full call-status label. */
export function normalizeCallStatus(v?: string): string {
  const t = (v || "").trim();
  const k = t.toLowerCase().replace(/[^a-z]/g, "");
  if (!k) return "";
  if (k === "a" || k === "answered" || k === "ans") return "Answered";
  if (k === "na" || k === "notanswered" || k === "nans" || k === "notans") return "Not Answered";
  if (k === "busy") return "Busy";
  if (k === "callback") return "Call back";
  if (k === "notreachable" || k === "nr") return "Not reachable";
  if (k === "notinterested" || k === "ni") return "Not interested";
  return t;
}
