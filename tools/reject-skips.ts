import type { TestEvent } from "node:test/reporters";

// Node normally exits successfully when tests are skipped or marked todo.
export default async function* rejectSkips(source: AsyncIterable<TestEvent>) {
  for await (const { type, data } of source) {
    if (type !== "test:pass" && type !== "test:fail") continue;
    if (data.skip === undefined && data.todo === undefined) continue;
    process.exitCode = 1;
    yield `Skipped or todo test is not allowed: ${data.file}: ${data.name}\n`;
  }
}
