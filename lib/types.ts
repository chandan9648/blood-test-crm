export type UserRole = "admin" | "manager";
export type CRMUser = { uid: string; name: string; email: string; role: UserRole; active?: boolean };
export type Client = {
  id: string; clientName: string; mobile: string; managerUid: string; managerName: string;
  nonServiceable: boolean; pinCode: string; callStatus: string; feedback: string;
  createdAt?: string; updatedAt?: string;
};
export type BookingStatus = "Pending" | "Completed" | "Cancelled" | "Rescheduled";
export type TestBooking = {
  id: string; clientId: string; clientName: string; testName: string; bookingDate: string;
  bookingTime: string; testDate: string; testTime: string; completionDate: string;
  completionTime: string; status: BookingStatus; testDone: boolean; platform: string;
  feedback: string; createdBy: string; createdAt?: string; updatedAt?: string;
};
