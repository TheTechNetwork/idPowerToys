import { NameCache } from './names';
import {
    describeApps, describeClientApps, describeDeviceFilter, describeGrant, describeLocations,
    describePlatforms, describeRisks, describeSession, describeUsers,
} from './policyText';
import { Presentation } from './pptx';

// Fills the PowerPoint template. This is the JavaScript version of powerpointgenerator/DocumentGenerator.cs:
// port changes from there to here. The names of the shapes come from the template.

const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const titleDate = (date) => `${String(date.getDate()).padStart(2, '0')} ${months[date.getMonth()]} ${date.getFullYear()}`;

const portalLink = ({ id }) =>
    `https://entra.microsoft.com/#view/Microsoft_AAD_ConditionalAccess/PolicyBlade/policyId/${encodeURIComponent(id ?? '')}`;

const lastModified = ({ modifiedDateTime, createdDateTime }) => {
    const date = modifiedDateTime ?? createdDateTime;
    return date ? `Last modified: ${date.slice(0, 10)}` : '';
};

const setTitle = (slide, { me, organization }, date) => {
    if (organization) {
        slide.setText('TenantId', organization.id);
        slide.setText('TenantName', organization.displayName);
        slide.setText('GeneratedBy', me ? `${me.displayName} (${me.userPrincipalName})` : '');
    }
    slide.setText('GenerationDate', titleDate(date));
};

const setHeader = (slide, policy, name) => {
    slide.setText('PolicyName', name);
    slide.setLink('PolicyName', portalLink(policy));
    slide.show(policy.state === 'enabled', 'StateEnabled');
    slide.show(policy.state === 'disabled', 'StateDisabled');
    slide.show(policy.state === 'enabledForReportingButNotEnforced', 'StateReportOnly');
    slide.setText('LastModified', lastModified(policy));
};

const setUsers = (slide, users) => {
    slide.setText('UserWorkload', users.name);
    slide.setLines('UserWorkloadIncExc', users.text);
    slide.show(users.isWorkload, 'IconWorkloadIdentity');
    slide.show(!users.isWorkload, 'IconGroupIdentity');
    slide.show(users.hasRoles, 'IconAssignedToRole');
    slide.show(users.hasGuests, 'IconAssignedToGuest');
};

const setApps = (slide, apps) => {
    slide.setText('CloudAppAction', apps.name);
    slide.setLines('CloudAppActionIncExc', apps.text);
    slide.show(apps.text, 'CloudAppActionIncExc');
    slide.show(apps.type === 'all', 'IconAccessAllCloudApps');
    slide.show(apps.type === 'selected', 'IconAccessSelectedCloudApps');
    slide.show(apps.type === 'office365', 'IconAccessOffice365', 'PicAccessOffice365');
    slide.show(apps.type === 'adminPortals', 'IconMicrosoftAdminPortal');
    slide.show(apps.type === 'registerSecurityInfo', 'IconAccessMySecurityInfo', 'PicAccessSecurityInfo');
    slide.show(apps.type === 'registerDevice', 'IconAccessRegisterOrJoinDevice', 'PicAccessRegisterDevice');
    slide.show(apps.type === 'authenticationContext', 'IconAccessAuthenticationContext');
    slide.show(apps.type === 'none', 'IconAccessAzureAD');
};

/** Fills in a condition, or leaves the shade over it when the policy doesn't use it. */
const setCondition = (slide, name, shade, text, options) => {
    if (text) { slide.setLines(name, text, options); }
    slide.show(!text, shade);
};

const setConditions = (slide, policy, names) => {
    setCondition(slide, 'Risks', 'ShadeRisk', describeRisks(policy));
    setCondition(slide, 'Platforms', 'ShadeDevicePlatforms', describePlatforms(policy));
    setCondition(slide, 'ClientAppTypes', 'ShadeClientApps', describeClientApps(policy));
    setCondition(slide, 'Locations', 'ShadeLocations', describeLocations(policy, names));
    setCondition(slide, 'DeviceFilters', 'ShadeFilterForDevices', describeDeviceFilter(policy), { boldHeadings: false });
};

const setGrant = (slide, grant) => {
    slide.setText('IconGrantCustomAuthLabel', grant.customFactors);
    slide.setText('IconGrantTermsOfUseLabel', grant.termsOfUse);
    slide.setText('IconGrantAuthenticationStrengthLabel', grant.strength);
    slide.show(grant.isGrant, 'IconGrantAccess', 'GrantLabelGrantAccess');
    slide.show(!grant.isGrant, 'IconBlockAccess', 'GrantLabelBlockAccess');
    slide.setText('GrantRequireLabel', grant.requireLabel);
    slide.show(grant.requireLabel, 'GrantRequireLabel');

    slide.show(!grant.requires('approvedApplication'), 'ShadeGrantApprovedClientApp');
    slide.show(grant.termsOfUse === null, 'ShadeGrantTermsOfUse');
    slide.show(grant.customFactors === null, 'ShadeGrantCustomAuthFactor');
    slide.show(!grant.requires('compliantApplication'), 'ShadeGrantAppProtectionPolicy');
    slide.show(!grant.requires('compliantDevice'), 'ShadeGrantCompliantDevice');
    slide.show(grant.strength === null, 'ShadeGrantAuthStrength');
    slide.show(!grant.requires('domainJoinedDevice'), 'ShadeGrantHybridAzureADJoined');
    slide.show(!grant.requires('mfa'), 'ShadeGrantMultifactorAuth');
    slide.show(!grant.requires('passwordChange'), 'ShadeGrantChangePassword');
};

const setSession = (slide, session) => {
    slide.show(session.appEnforced === null, 'ShadeSessionAppEnforced');
    slide.show(session.cloudAppSecurity === null, 'ShadeSessionCas');
    slide.setText('SessionCasType', session.cloudAppSecurity);
    slide.show(session.frequency === null, 'ShadeSessionSif');
    slide.setText('SessionSifInterval', session.frequency);
    slide.show(session.persistentBrowser === null, 'ShadeSessionPersistentBrowser');
    slide.setText('SessionPersistenBrowserMode', session.persistentBrowser);
    slide.show(session.accessEvaluation === null, 'ShadeSessionCae');
    if (session.accessEvaluation !== null) {
        slide.setText('SessionCaeMode', session.accessEvaluation);
        slide.show(session.isAccessEvaluationOff, 'IconSessionCaeDisable');
    }
    slide.show(session.noResilience === null, 'ShadeSessionDisableResilience');
    slide.show(session.secureSignIn === null, 'ShadeSessionSecureSignIn');
};

const notesFor = (policy, name) => {
    // The name in the JSON has to be hidden as well when policy names are hidden.
    const json = JSON.stringify({ ...policy, displayName: name }, (key, value) => value ?? undefined, 2);
    return [name, `Portal link: ${portalLink(policy)}`, json].join('\n');
};

const maskedPolicyName = (index, users, apps, grant) =>
    `CA${String(index).padStart(3, '0')}-${users.name}-${apps.name}${grant.name}-${grant.isGrant ? 'Grant' : 'Block'}`;

const sections = [
    ['Enabled Policies', 'enabled'],
    ['Report-only Policies', 'enabledForReportingButNotEnforced'],
    ['Disabled Policies', 'disabled'],
];

const byName = (a, b) => (a.displayName ?? '').localeCompare(b.displayName ?? '');

/**
 * Makes the deck. The tenant holds the policies, the names of what they refer to, and optionally who asked for it:
 * { policies, names, contexts, me, organization }.
 */
export const createDeck = (template, tenant, options = {}, date = new Date()) => {
    const { names = new NameCache(), contexts = new NameCache() } = tenant;
    const deck = new Presentation(template);
    setTitle(deck.slide(0), tenant, date);

    const policies = [...tenant.policies].sort(byName);
    const groups = options.groupSlidesByState === false
        ? [['Policies', policies]]
        : sections.map(([title, state]) => [title, policies.filter((policy) => policy.state === state)]);

    for (const [title, members] of groups.filter((group) => group[1].length > 0)) {
        const section = deck.addSection(title);
        members.forEach((policy, i) => {
            const users = describeUsers(policy, names);
            const apps = describeApps(policy, names, contexts);
            const grant = describeGrant(policy, names);
            const name = options.isMaskPolicy ? maskedPolicyName(i + 1, users, apps, grant) : policy.displayName;

            const slide = deck.copySlide(1, section);
            setHeader(slide, policy, name);
            setUsers(slide, users);
            setApps(slide, apps);
            setConditions(slide, policy, names);
            setGrant(slide, grant);
            setSession(slide, describeSession(policy));
            deck.addNotes(slide, notesFor(policy, name));
        });
    }

    deck.removeSlide(1);
    deck.setProperties({ author: tenant.me?.displayName ?? 'idPowerToys', date });
    return deck.save();
};
