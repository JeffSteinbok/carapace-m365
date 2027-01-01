const FEATURE_POLICY = /** @type {const} */ ({
  "Contacts.Read": {
    scopes: ["Contacts.Read"],
    implies: [],
  },
  "Mail.Read": {
    scopes: ["Mail.Read"],
    implies: [],
  },
  "Mail.ReadWrite": {
    scopes: ["Mail.ReadWrite"],
    implies: ["Mail.Read"],
  },
  "Mail.Send": {
    scopes: ["Mail.Send"],
    implies: [],
  },
  "MailboxSettings.Read": {
    scopes: ["MailboxSettings.Read"],
    implies: [],
  },
  "MailboxSettings.ReadWrite": {
    scopes: ["MailboxSettings.ReadWrite"],
    implies: ["MailboxSettings.Read"],
  },
  "Calendars.ReadBasic": {
    scopes: ["Calendars.ReadBasic"],
    implies: [],
  },
  "Calendars.Read": {
    scopes: ["Calendars.Read"],
    implies: [],
  },
  "Calendars.ReadWrite": {
    scopes: ["Calendars.ReadWrite"],
    implies: ["Calendars.Read"],
  },
  "Tasks.Read": {
    scopes: ["Tasks.Read"],
    implies: [],
  },
  "Tasks.ReadWrite": {
    scopes: ["Tasks.ReadWrite"],
    implies: ["Tasks.Read"],
  },
  "Files.Read": {
    scopes: ["Files.Read"],
    implies: [],
  },
  "Files.ReadWrite": {
    scopes: ["Files.ReadWrite"],
    implies: ["Files.Read"],
  },
  // Separate OneNote grants. Even an append-only profile needn't request
  // additional scopes for reading or creating pages.
  "Notes.Create": {
    scopes: ["Notes.Create"],
    implies: [],
  },
  "Notes.Read": {
    scopes: ["Notes.Read"],
    implies: [],
  },
  "Notes.ReadWrite": {
    scopes: ["Notes.ReadWrite"],
    implies: [],
  },
});

for (const definition of Object.values(FEATURE_POLICY)) {
  Object.freeze(definition.scopes);
  Object.freeze(definition.implies);
  Object.freeze(definition);
}

export const M365_FEATURE_POLICY = Object.freeze(FEATURE_POLICY);

/** @typedef {keyof typeof M365_FEATURE_POLICY} M365Feature */

export const M365_FEATURES = Object.freeze(
  /** @type {M365Feature[]} */ (Object.keys(M365_FEATURE_POLICY)),
);

// Feature inputs use Graph spelling. Only the configured feature policy enables
// tools. A token's grants never populate plugin or broker configuration.
const featureNames = new Map(M365_FEATURES.map(name => [name.toLowerCase(), name]));

export const DEFAULT_M365_FEATURES = Object.freeze(
  /** @type {const} */ ([
    "Calendars.ReadWrite",
    "Mail.ReadWrite",
    "Mail.Send",
    "Tasks.ReadWrite",
  ]),
);

export class UnknownM365FeatureError extends Error {
  /** @param {readonly string[]} unknownFeatures */
  constructor(unknownFeatures) {
    super(`Unknown Microsoft 365 feature(s): ${unknownFeatures.join(", ")}`);
    this.name = "UnknownM365FeatureError";
    this.unknownFeatures = [...unknownFeatures];
  }
}

/**
 * @param {readonly unknown[]} values
 * @returns {M365Feature[]}
 */
export function normalizeM365Features(values) {
  /** @type {M365Feature[]} */
  const normalized = [];
  const seen = new Set();
  const unknown = [];

  for (const value of values) {
    if (typeof value !== "string") {
      throw new TypeError("Microsoft 365 features must be strings");
    }
    const key = value.trim().toLowerCase();
    if (!key) continue;
    const feature = featureNames.get(key);
    if (!feature) {
      unknown.push(key);
      continue;
    }
    if (!seen.has(feature)) {
      seen.add(feature);
      normalized.push(feature);
    }
  }

  if (unknown.length) throw new UnknownM365FeatureError(unknown);
  return normalized;
}

/**
 * @param {string | readonly unknown[] | null | undefined} value
 * @param {readonly M365Feature[]} [fallback]
 * @returns {M365Feature[]}
 */
export function parseM365Features(value, fallback = DEFAULT_M365_FEATURES) {
  if (value === undefined || value === null) {
    return normalizeM365Features(fallback);
  }
  if (typeof value === "string") {
    return normalizeM365Features(value.split(","));
  }
  if (!Array.isArray(value)) {
    throw new TypeError("Microsoft 365 features must be an array or comma-separated string");
  }
  return normalizeM365Features(value);
}

/**
 * @param {readonly unknown[]} features
 * @returns {M365Feature[]}
 */
export function expandM365Features(features) {
  const expanded = normalizeM365Features(features);
  const seen = new Set(expanded);

  for (let index = 0; index < expanded.length; index += 1) {
    const feature = expanded[index];
    for (const implied of M365_FEATURE_POLICY[feature].implies) {
      if (!seen.has(implied)) {
        seen.add(implied);
        expanded.push(implied);
      }
    }
  }

  return expanded;
}

/**
 * Expand each side independently. Never let a broader account token or
 * an agent assignment supply a feature missing from the other side.
 * @param {readonly unknown[]} features
 * @param {readonly unknown[] | undefined} assignment
 * @returns {M365Feature[]}
 */
export function effectiveM365Features(features, assignment) {
  const available = expandM365Features(features);
  if (!assignment) return [];
  if (assignment.length === 1 && assignment[0] === "*") return available;
  const granted = new Set(expandM365Features(assignment));
  return available.filter(feature => granted.has(feature));
}

/**
 * @param {readonly unknown[]} features
 * @param {unknown} requiredFeature
 * @returns {boolean}
 */
export function isM365FeatureEnabled(features, requiredFeature) {
  const [required] = normalizeM365Features([requiredFeature]);
  return required !== undefined && expandM365Features(features).includes(required);
}

/**
 * @param {readonly unknown[]} features
 * @returns {string[]}
 */
export function deriveFeatureGraphScopes(features) {
  const scopes = [];
  const seen = new Set();
  for (const feature of normalizeM365Features(features)) {
    for (const scope of M365_FEATURE_POLICY[feature].scopes) {
      const key = scope.toLowerCase();
      if (!seen.has(key)) {
        seen.add(key);
        scopes.push(scope);
      }
    }
  }
  return scopes;
}

/**
 * @param {readonly unknown[]} features
 * @returns {string[]}
 */
export function deriveAllowedGraphScopes(features) {
  return deriveFeatureGraphScopes(expandM365Features(features));
}

/**
 * @param {readonly unknown[]} scopes
 * @returns {string[]}
 */
export function normalizeGraphScopeNames(scopes) {
  const normalized = [];
  const seen = new Set();
  for (const value of scopes) {
    if (typeof value !== "string") {
      throw new TypeError("Microsoft Graph scopes must be strings");
    }
    const scope = value.trim();
    if (!scope) continue;
    const key = scope.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      normalized.push(scope);
    }
  }
  return normalized;
}

/**
 * @param {readonly unknown[]} scopes
 * @returns {{ features: M365Feature[], unknownScopes: string[] }}
 */
export function inferM365FeaturesFromScopes(scopes) {
  /** @type {Map<string, M365Feature>} */
  const scopeToFeature = new Map();
  for (const feature of M365_FEATURES) {
    for (const scope of M365_FEATURE_POLICY[feature].scopes) {
      scopeToFeature.set(scope.toLowerCase(), feature);
    }
  }

  const features = [];
  const unknownScopes = [];
  for (const scope of normalizeGraphScopeNames(scopes)) {
    const feature = scopeToFeature.get(scope.toLowerCase());
    if (feature) features.push(feature);
    else unknownScopes.push(scope);
  }
  return {
    features: normalizeM365Features(features),
    unknownScopes,
  };
}

/**
 * @param {readonly unknown[]} requestedScopes
 * @param {readonly unknown[]} features
 * @returns {string[]}
 */
export function getDisallowedGraphScopes(requestedScopes, features) {
  const allowed = new Set(
    deriveAllowedGraphScopes(features).map((scope) => scope.toLowerCase()),
  );
  return normalizeGraphScopeNames(requestedScopes).filter(
    (scope) => !allowed.has(scope.toLowerCase()),
  );
}

export const PERSONAL_CLIENT_ID = "0c3df71b-4dc2-49a7-b6e7-e5c3c48bf501";

/** @param {string} tenant @param {string} clientId */
export function checkMicrosoftApp(tenant, clientId) {
  if (!/^[a-z0-9][a-z0-9.-]*$/i.test(tenant) || !clientId?.trim()) {
    throw new Error("Specify a Microsoft tenant and app client ID");
  }
  if (tenant.toLowerCase() !== "consumers" && clientId.toLowerCase() === PERSONAL_CLIENT_ID) {
    throw new Error("Use your own Microsoft app client ID for a work or mixed tenant");
  }
}

/** Check every requested name, including implied reads. Never infer local features from a token.
 * @param {unknown} scope @param {readonly string[]} requested */
export function hasGraphGrants(scope, requested) {
  if (typeof scope !== "string") return false;
  const grants = new Set(scope.toLowerCase().split(/\s+/).map(name =>
    name.replace(/^https:\/\/graph\.microsoft\.com\//, "")));
  return requested.every(name => grants.has(name.toLowerCase().replace(/^https:\/\/graph\.microsoft\.com\//, "")));
}
