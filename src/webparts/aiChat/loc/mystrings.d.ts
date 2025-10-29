declare interface IAIChatWebPartStrings {
  WelcomeMessage: string;
  PlaceholderMessage: string;
  SendButton: string;
  SendingButton: string;
  ErrorMessage: string;
  InitializingMessage: string;
}

declare module 'AIChatWebPartStrings' {
  const strings: IAIChatWebPartStrings;
  export = strings;
}
