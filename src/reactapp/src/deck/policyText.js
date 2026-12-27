// The words on a policy's slide. This is the JavaScript version of powerpointgenerator/PolicyViews:
// port changes from there to here. "text" is one paragraph per line.

const include = '✅ Include';
const exclude = '🚫 Exclude';

const has = (list) => (list?.length ?? 0) > 0;
const toText = (lines) => lines.join('\n').trimEnd();
const labels = (ids, names) => ids.map((id) => ` - ${names.label(id)}`);

const externalTenantLines = (tenants, names) => {
    if (tenants?.membershipKind === 'all') { return ['  All external Azure AD organizations']; }
    if (tenants?.membershipKind === 'enumerated' && tenants.members) {
        return ['  Selected external Azure AD organizations', ...tenants.members.map((id) => `    - ${names.label(id)}`)];
    }
    return [];
};

const userLines = (title, guests, roles, groups, users, names) => {
    if (!guests && !has(roles) && !has(groups) && !has(users)) { return []; }
    const lines = [title];
    if (guests) { lines.push(' Guest or external users', ...externalTenantLines(guests.externalTenants, names)); }
    if (has(roles)) { lines.push(' Directory roles', ...labels(roles, names)); }
    if (has(groups)) { lines.push(' Groups', ...labels(groups, names)); }
    if (has(users)) { lines.push(' Users', ...labels(users, names)); }
    return [...lines, ''];
};

export const describeUsers = (policy, names) => {
    const { users = {}, clientApplications } = policy.conditions ?? {};
    const included = clientApplications?.includeServicePrincipals;
    if (has(included)) {
        const excluded = clientApplications.excludeServicePrincipals;
        const lines = [`${include}:`];
        if (included[0] === 'ServicePrincipalsInMyTenant') {
            lines.push('  - All owned service principals');
        } else {
            lines.push(...labels(included, names));
        }
        if (has(excluded)) { lines.push(`${exclude}:`, ...labels(excluded, names)); }
        return { name: 'Workload identity', isWorkload: true, text: toText(lines) };
    }

    const user = users ?? {};
    return {
        name: 'Users',
        isWorkload: false,
        hasRoles: has(user.includeRoles),
        hasGuests: Boolean(user.includeGuestsOrExternalUsers),
        text: toText([
            ...userLines(`${include}:`, user.includeGuestsOrExternalUsers, user.includeRoles, user.includeGroups, user.includeUsers, names),
            ...userLines(`${exclude}:`, user.excludeGuestsOrExternalUsers, user.excludeRoles, user.excludeGroups, user.excludeUsers, names),
        ]),
    };
};

/** Apps that get their own picture when they are the only app in the policy. */
const picturedApps = {
    Office365: { type: 'office365', name: 'Office 365' },
    MicrosoftAdminPortals: { type: 'adminPortals', name: 'Microsoft Admin Portals' },
};

const filterLines = (rule) => [' Filter', `    ${rule}`];

export const describeApps = (policy, names, contexts) => {
    const apps = policy.conditions?.applications ?? {};
    const included = apps.includeApplications ?? [];
    const excluded = apps.excludeApplications ?? [];
    const actions = apps.includeUserActions ?? [];
    const references = apps.includeAuthenticationContextClassReferences ?? [];
    const filter = apps.applicationFilter;

    if (has(included) || filter?.mode === 'include') {
        if (included.includes('None')) { return { type: 'none', name: 'Microsoft Entra', text: '' }; }

        if (included.length === 1 && filter?.mode !== 'include' && picturedApps[included[0]]) {
            return { ...picturedApps[included[0]], text: '' };
        }

        const lines = [`${include}:`];
        if (filter?.mode === 'include') { lines.push(...filterLines(filter.rule)); }
        lines.push(...labels(included, names));
        if (has(excluded) || filter?.mode === 'exclude') {
            lines.push('', `${exclude}:`);
            if (filter?.mode === 'exclude') { lines.push(...filterLines(filter.rule)); }
            lines.push(...labels(excluded, names));
        }
        const isAll = included.includes('All');
        return { type: isAll ? 'all' : 'selected', name: isAll ? 'All cloud apps' : 'Selected cloud apps', text: toText(lines) };
    }
    if (actions.includes('urn:user:registersecurityinfo')) {
        return { type: 'registerSecurityInfo', name: 'Register security information', text: '' };
    }
    if (actions.includes('urn:user:registerdevice')) {
        return { type: 'registerDevice', name: 'Register or join devices ', text: '' };
    }
    if (!has(actions) && has(references)) {
        return { type: 'authenticationContext', name: 'Authentication context', text: toText(labels(references, contexts)) };
    }
    return { type: 'unknown', name: '', text: 'Unknown' };
};

const riskNames = { hidden: 'Hidden', high: 'High', medium: 'Medium', low: 'Low', none: 'No risk' };

export const describeRisks = (policy) => {
    const section = (title, levels) => (has(levels)
        ? [title, ...levels.filter((level) => riskNames[level]).map((level) => ` - ${riskNames[level]}`), '']
        : []);
    const { userRiskLevels, signInRiskLevels, servicePrincipalRiskLevels } = policy.conditions ?? {};
    return toText([
        ...section('User risk:', userRiskLevels),
        ...section('Sign-in risk:', signInRiskLevels),
        ...section('Service principal risk:', servicePrincipalRiskLevels),
    ]);
};

const platformNames = {
    all: 'All',
    android: '📱Android',
    iOS: '📱 iOS',
    linux: '💻 Linux',
    macOS: '💻 macOS',
    windows: '💻 Windows',
    windowsPhone: '☎️ Windows Phone',
};

export const describePlatforms = (policy) => {
    const section = (title, platforms) => (has(platforms)
        ? [title, ...platforms.filter((platform) => platformNames[platform]).map((platform) => ` - ${platformNames[platform]}`), '']
        : []);
    const { includePlatforms, excludePlatforms } = policy.conditions?.platforms ?? {};
    return toText([...section(include, includePlatforms), ...section(exclude, excludePlatforms)]);
};

const clientAppNames = {
    browser: 'Browser',
    mobileAppsAndDesktopClients: 'Mobile app and desktop clients',
    exchangeActiveSync: 'Exchange ActiveSync clients',
    easSupported: 'Exchange ActiveSync clients',
    other: 'Other legacy clients',
};

export const describeClientApps = (policy) => {
    const types = policy.conditions?.clientAppTypes ?? [];
    // The Entra admin center shows "all" as "Not configured", so leave it out as well.
    if (types.includes('all')) { return ''; }
    return toText(types.filter((type) => clientAppNames[type]).map((type) => ` - ${clientAppNames[type]}`));
};

export const describeLocations = (policy, names) => {
    const { includeLocations, excludeLocations } = policy.conditions?.locations ?? {};
    const section = (title, ids) => (has(ids) ? [title, ...labels(ids, names), ''] : []);
    return toText([...section(include, includeLocations), ...section(exclude, excludeLocations)]);
};

export const describeDeviceFilter = (policy) => {
    const filter = policy.conditions?.devices?.deviceFilter;
    if (!filter) { return ''; }
    return toText([filter.mode === 'include' ? 'Include when' : 'Exclude when', filter.rule ?? '']);
};

const builtInControls = {
    approvedApplication: '-Approved App',
    compliantApplication: '-Compliant App',
    compliantDevice: '-Compliant Device',
    domainJoinedDevice: '-HAADJ',
    mfa: '-MFA',
    passwordChange: '-Password Change',
};

export const describeGrant = (policy, names) => {
    const grant = policy.grantControls ?? {};
    const builtIn = grant.builtInControls ?? [];
    const factors = grant.customAuthenticationFactors ?? [];
    const terms = grant.termsOfUse ?? [];
    const strength = grant.authenticationStrength;

    const controls = builtIn.filter((control) => builtInControls[control]);
    const count = controls.length + factors.length + terms.length;
    // The names of the custom factors, terms of use and strength are null when the policy doesn't use them.
    return {
        isGrant: !builtIn.includes('block'),
        name: controls.map((control) => builtInControls[control]).join('')
            + (has(factors) ? '-3PMFA' : '')
            + (has(terms) ? '-ToU' : '')
            + (strength ? '-MFA Strength' : ''),
        requires: (control) => controls.includes(control),
        requireLabel: count > 1 ? { AND: 'Require ALL', OR: 'Require ONE' }[grant.operator] ?? '' : '',
        customFactors: has(factors) ? factors.join(', ') : null,
        termsOfUse: has(terms) ? terms.map((id) => names.label(id, 'Terms of use')).join(', ') : null,
        strength: strength ? `Auth strength:${strength.displayName ?? ''}` : null,
    };
};

const cloudAppSecurityNames = {
    monitorOnly: 'Monitor cloud apps',
    blockDownloads: 'Block downloads',
    mcasConfigured: 'Use custom policy',
};
const persistentBrowserNames = { always: 'Always persistent', never: 'Never persistent' };
const accessEvaluationNames = {
    disabled: 'Disabled',
    strictEnforcement: 'Strictly enforce location policies',
    strictLocation: 'Strictly enforce location policies',
};

const describeFrequency = ({ frequencyInterval, type, value }) => {
    if (frequencyInterval === 'everyTime') { return 'Every time'; }
    if (frequencyInterval !== 'timeBased') { return ''; }
    return `${value} ${value === 1 ? type?.replace(/s$/, '') : type}`;
};

/** Each control is null when the policy doesn't use it, or else the words to show with it. */
export const describeSession = (policy) => {
    const session = policy.sessionControls ?? {};
    const when = (control, describe) => (control?.isEnabled ? describe(control) ?? '' : null);
    const evaluation = session.continuousAccessEvaluation;
    return {
        appEnforced: when(session.applicationEnforcedRestrictions, () => ''),
        cloudAppSecurity: when(session.cloudAppSecurity, (control) => cloudAppSecurityNames[control.cloudAppSecurityType]),
        frequency: when(session.signInFrequency, describeFrequency),
        persistentBrowser: when(session.persistentBrowser, (control) => persistentBrowserNames[control.mode]),
        accessEvaluation: evaluation ? accessEvaluationNames[evaluation.mode] ?? '' : null,
        isAccessEvaluationOff: evaluation?.mode === 'disabled',
        noResilience: session.disableResilienceDefaults ? '' : null,
        secureSignIn: when(session.secureSignInSession, () => ''),
    };
};
