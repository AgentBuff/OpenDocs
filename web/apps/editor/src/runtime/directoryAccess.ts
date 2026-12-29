// A directory outage affects every file. An older /access request may still
// complete successfully after the server has stopped trusting the directory.
const changes = new EventTarget();
let generation = 0;
let expired = false;

export function directoryExpired() {
  return expired;
}
export function directoryGeneration() {
  return generation;
}

export function subscribeDirectory(notify: () => void) {
  changes.addEventListener("change", notify);
  return () => changes.removeEventListener("change", notify);
}

// The typed client retains the server envelope. The editor client exposes code directly.
export function isDirectoryExpiry(error: unknown): boolean {
  if (
    !error ||
    typeof error !== "object" ||
    !("status" in error) ||
    error.status !== 503
  )
    return false;
  const body = "envelope" in error ? error.envelope : error;
  return (
    !!body &&
    typeof body === "object" &&
    "code" in body &&
    body.code === "directory_expired"
  );
}

export async function inspectDirectoryResponse(response: Response) {
  if (
    response.status === 503 &&
    response.headers.get("content-type")?.includes("application/json")
  ) {
    const body = await response
      .clone()
      .json()
      .catch(() => null);
    if (body?.code === "directory_expired") {
      generation++;
      expired = true;
      changes.dispatchEvent(new Event("change"));
    }
  }
  return response;
}

// Only the mounted viewer can acknowledge its latest committed policy (or
// the removal of denied content). Other successful API reads do not count.
export function acknowledgeDirectory(checked: number) {
  if (!expired || checked !== generation) return;
  expired = false;
  changes.dispatchEvent(new Event("change"));
}
