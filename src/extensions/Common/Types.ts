export interface ITask {
  Id: number;
  Title: string;
  Status: string;
  DueDate: string;
  AssignedTo: {
    Title: string;
    EMail: string;
  };
}

// ✅ Add this
export interface ISiteConfig {
  Title: string;
  Message: string;
  IsActive: boolean;
  BgColor: string;
}