/** What a person is told when something fails: the words of the failure and its advice, which travel in two fields. */
export const told = (error: unknown): string => {
  const e = error as { message?: string; remedy?: string };
  return `${e.message} ${e.remedy ?? ''}`;
};

/** The same promise, rejecting with both in one message, for `rejects.toThrow`. */
export const withAdvice = <T>(work: Promise<T>): Promise<T> =>
  work.catch((error: unknown) => {
    throw new Error(told(error));
  });
