declare interface IFlowControlStrings {
  Run: string;
  SignIn: string;
  KeepOpen: string;
}
declare module 'FlowControlStrings' {
  const strings: IFlowControlStrings;
  export = strings;
}
