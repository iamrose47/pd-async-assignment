import dotenv from "dotenv";
import type { PipedrivePerson } from "./types/pipedrive";
import inputData from "./mappings/inputData.json";
import mappings from "./mappings/mappings.json";

dotenv.config();

/**
 * syncPdPerson() — Synchronize inputData with a Pipedrive Person
 *
 * Functionality:
 *  - Builds a Pipedrive payload from inputData.json using mappings.json
 *  - Validates email and phone fields before including them
 *  - Searches by exact person name to avoid duplicates
 *  - Updates an existing person if found, otherwise creates a new one
 *  - Retries on rate-limit (429) and transient (5xx) API errors
 *
 * Edge Cases Handled:
 *  1. Missing name in input/mappings → throws error, as name is required by Pipedrive.
 *  2. Payload with only name (no valid contact details) → throws error to avoid useless entries.
 *  3. Invalid emails or phone numbers → skipped with a warning instead of failing the sync.
 */

const apiKey = process.env.PIPEDRIVE_API_KEY;
const companyDomain = process.env.PIPEDRIVE_COMPANY_DOMAIN;

if (!apiKey || !companyDomain) {
  throw new Error("Missing PIPEDRIVE_API_KEY or PIPEDRIVE_COMPANY_DOMAIN in .env file");
}

// --- BASE URLS ---
const BASE_V1 = `https://${companyDomain}.pipedrive.com/v1`;
const BASE_V2 = `https://${companyDomain}.pipedrive.com/api/v2`;

// --- TYPES ---
type Mapping = { pipedriveKey: string; inputKey: string };
type Input = Record<string, any>;
type ApiResponse<T> = { success: boolean; data: T; error?: string };

// --- HELPERS ---
/** Fetch nested property by path like "profile.address.city" */
const getByPath = (obj: Input, path: string): any =>
  path.split(".").reduce((acc, key) => (acc ? acc[key] : undefined), obj);

/** Validate email format */
const isValidEmail = (email: string): boolean => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);

/** Validate phone number (simple digits check, extend if needed) */
const isValidPhone = (phone: string): boolean => /^\+?[0-9\s-]+$/.test(phone);

/** Convert input data into a payload matching Pipedrive API fields. */
const buildPayload = (input: Input, maps: Mapping[]): Record<string, any> => {
  const payload: Record<string, any> = {};

  for (const { pipedriveKey, inputKey } of maps) {
    const value = getByPath(input, inputKey);
    if (value == null || value === "") continue;

    switch (pipedriveKey) {
      case "email":
        if (isValidEmail(value)) {
          payload.email = [{ label: "work", value, primary: true }];
        } else {
          console.warn(`Skipping invalid email: ${value}`);
        }
        break;
      case "phone":
        if (isValidPhone(value)) {
          payload.phone = [{ label: "home", value, primary: true }];
        } else {
          console.warn(`Skipping invalid phone number: ${value}`);
        }
        break;
      case "name":
        payload.name = String(value);
        break;
      default:
        payload[pipedriveKey] = value;
    }
  }
  return payload;
};

/**
 * Fetch wrapper with retry for transient errors (429, 5xx)
 */
const pdFetch = async <T>(url: string, init?: RequestInit, retries = 3): Promise<T> => {
  try {
    const res = await fetch(url, {
      ...init,
      headers: { "Content-Type": "application/json" },
    });

    if (!res.ok) {
      const errorBody = await res.text();

      // Retry on rate limit (429) or server errors (5xx)
      if ((res.status === 429 || res.status >= 500) && retries > 0) {
        const delay = (4 - retries) * 1000; // backoff: 1s, 2s, 3s
        console.warn(`Retrying in ${delay}ms due to error ${res.status}...`);
        await new Promise((r) => setTimeout(r, delay));
        return pdFetch<T>(url, init, retries - 1);
      }

      throw new Error(`Pipedrive API ${res.status}: ${errorBody}`);
    }

    const data: ApiResponse<T> = await res.json();
    if (!data.success) {
      throw new Error(`Pipedrive API error: ${data.error}`);
    }

    return data.data;
  } catch (err) {
    console.error("API request failed:", err);
    throw err;
  }
};

// --- PIPEDRIVE OPERATIONS ---
const searchPersonByName = async (name: string): Promise<number | null> => {
  const url = `${BASE_V2}/persons/search?term=${encodeURIComponent(
    name
  )}&exact_match=true&api_token=${apiKey}`;

  try {
    const data = await pdFetch<{ items: Array<{ item: { id: number } }> }>(url);
    return data?.items?.[0]?.item.id ?? null;
  } catch (err) {
    console.error(`Failed to search person by name "${name}"`, err);
    return null; // fallback: act as if person doesn't exist
  }
};

const createPerson = async (payload: any): Promise<PipedrivePerson> => {
  const url = `${BASE_V1}/persons?api_token=${apiKey}`;
  return pdFetch<PipedrivePerson>(url, {
    method: "POST",
    body: JSON.stringify(payload),
  });
};

const updatePerson = async (id: number, payload: any): Promise<PipedrivePerson> => {
  const url = `${BASE_V1}/persons/${id}?api_token=${apiKey}`;
  return pdFetch<PipedrivePerson>(url, {
    method: "PUT",
    body: JSON.stringify(payload),
  });
};

// --- MAIN FUNCTION ---
const syncPdPerson = async (): Promise<PipedrivePerson> => {
  // 1. Build payload
  const payload = buildPayload(inputData, mappings);

  // Edge case 1: Missing name
  if (!payload.name) {
    throw new Error("No 'name' found in input/mappings. Person cannot be synced.");
  }

  // Edge case 2: If payload is empty (all invalid/blank values)
  if (Object.keys(payload).length === 1 && payload.name) {
    throw new Error("Only 'name' present, no valid contact details found.");
  }

  console.log("Final Payload being sent to Pipedrive:");
  console.log(JSON.stringify(payload, null, 2));

  // 2. Search existing person
  const existingId = await searchPersonByName(payload.name);

  // 3. Update or create person
  if (existingId) {
    console.log(`Updating existing person (ID: ${existingId})...`);
    return updatePerson(existingId, payload);
  } else {
    console.log("Creating new person...");
    return createPerson(payload);
  }
};

// --- RUN SCRIPT ---
(async () => {
  try {
    const person = await syncPdPerson();
    console.log("Synced Pipedrive person:", person);
  } catch (err) {
    console.error("Failed to sync Pipedrive person:", err);
    process.exit(1);
  }
})();
