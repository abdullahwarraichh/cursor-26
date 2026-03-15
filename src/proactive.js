// src/proactive.js — Proactive intelligence layer
//
// Before executing any task, this module asks:
//   "What would a smart assistant automatically check here?"
//   "What would the user regret not knowing in 10 minutes?"
//
// Returns 0-3 relevant insights that get surfaced BEFORE execution,
// giving the user a chance to adjust before anything happens.

const Anthropic = require('@anthropic-ai/sdk');
const fs = require('fs');
const path = require('path');

const client = new Anthropic();
const MODEL = 'claude-haiku-4-5-20251001'; // fast + cheap for this layer

const PROFILE_PATH = path.join(__dirname, '../data/user-profile.json');

// ---------------------------------------------------------------------------
// Task category map — used to give Claude focused context about what to check
// ---------------------------------------------------------------------------

const TASK_CATEGORIES = {
  travel: {
    match: /\b(flight|hotel|airbnb|book|travel|trip|visit|conference|uber|lyft|rental car|cruise)\b/i,
    focusAreas: 'calendar conflicts on travel dates, weather at destination, budget vs alternatives, return journey planned, any visa/entry requirements',
  },
  communication: {
    match: /\b(email|message|send|reply|dm|slack|text|call|write to|reach out)\b/i,
    focusAreas: 'pending unreplied messages from this person, attachments mentioned in message body but not attached, tone/formality match for recipient, sensitive info, recipient timezone',
  },
  scheduling: {
    match: /\b(meeting|calendar|schedule|appointment|call|zoom|book a time|reschedule)\b/i,
    focusAreas: 'conflicts with existing events, other attendees availability, timezone differences, buffer time between back-to-back meetings',
  },
  data: {
    match: /\b(excel|spreadsheet|chart|graph|data|csv|table|pivot|analyze|report)\b/i,
    focusAreas: 'missing or null values that could skew results, whether chart type matches data type (trend vs comparison vs distribution), outliers, data freshness',
  },
  purchase: {
    match: /\b(buy|purchase|order|checkout|pay|subscribe|upgrade|plan)\b/i,
    focusAreas: 'whether a free trial or discount code exists, if this replaces an existing subscription they should cancel, whether cheaper alternatives exist',
  },
  file: {
    match: /\b(delete|remove|move|rename|overwrite|format|wipe|clear)\b/i,
    focusAreas: 'whether this action is reversible, if there is a backup, if other people depend on this file',
  },
  deadline: {
    match: /\b(submit|deadline|due|finish|complete|turn in|deliver)\b/i,
    focusAreas: 'actual deadline time vs just the date, any dependencies or approvals needed before submission, whether there are any incomplete sections',
  },
};

// ---------------------------------------------------------------------------
// User profile loader
// ---------------------------------------------------------------------------

function loadUserProfile() {
  try {
    const raw = fs.readFileSync(PROFILE_PATH, 'utf-8');
    const profile = JSON.parse(raw);
    const parts = [];

    if (profile.name) parts.push(`User: ${profile.name}`);
    if (profile.role) parts.push(`Role: ${profile.role}`);
    if (profile.company) parts.push(`Company: ${profile.company}`);
    if (profile.timezone) parts.push(`Timezone: ${profile.timezone}`);
    if (profile.about) parts.push(`About: ${profile.about}`);

    if (profile.calendar && profile.calendar.length > 0) {
      parts.push(`Upcoming calendar events:\n${profile.calendar.map(e => `  - ${e}`).join('\n')}`);
    }

    if (profile.contacts && profile.contacts.length > 0) {
      parts.push(`Known contacts:\n${profile.contacts.map(c => `  - ${c}`).join('\n')}`);
    }

    if (profile.currentProjects && profile.currentProjects.length > 0) {
      parts.push(`Current projects:\n${profile.currentProjects.map(p => `  - ${p}`).join('\n')}`);
    }

    if (profile.preferences && Object.keys(profile.preferences).length > 0) {
      const prefs = Object.entries(profile.preferences).map(([k, v]) => `  - ${k}: ${v}`).join('\n');
      parts.push(`Preferences:\n${prefs}`);
    }

    return parts.length > 0 ? parts.join('\n') : null;
  } catch {
    return null;
  }
}

// ---------------------------------------------------------------------------
// Save / update user profile (called when agent learns new info about the user)
// ---------------------------------------------------------------------------

function updateUserProfile(updates) {
  try {
    let profile = {};
    try {
      profile = JSON.parse(fs.readFileSync(PROFILE_PATH, 'utf-8'));
    } catch { /* file doesn't exist yet */ }

    // Merge updates
    for (const [key, value] of Object.entries(updates)) {
      if (Array.isArray(profile[key]) && Array.isArray(value)) {
        // Append to arrays, avoid duplicates
        profile[key] = [...new Set([...profile[key], ...value])];
      } else {
        profile[key] = value;
      }
    }

    fs.writeFileSync(PROFILE_PATH, JSON.stringify(profile, null, 2));
    console.log('[proactive] User profile updated:', Object.keys(updates).join(', '));
  } catch (err) {
    console.error('[proactive] Failed to update user profile:', err.message);
  }
}

// ---------------------------------------------------------------------------
// Detect task category from text
// ---------------------------------------------------------------------------

function detectCategory(taskText) {
  for (const [name, { match, focusAreas }] of Object.entries(TASK_CATEGORIES)) {
    if (match.test(taskText)) {
      return { name, focusAreas };
    }
  }
  return null;
}

// ---------------------------------------------------------------------------
// Main: run proactive checks for a task
// Returns array of insight strings (empty if nothing worth flagging)
// ---------------------------------------------------------------------------

async function runProactiveChecks(task, screenContext) {
  const userProfile = loadUserProfile();
  const category = detectCategory(task);

  // Build a focused prompt based on what we know
  const categoryHint = category
    ? `This is a ${category.name} task. Key things to check: ${category.focusAreas}.`
    : 'This is a general task.';

  const profileSection = userProfile
    ? `\n\nUser context:\n${userProfile}`
    : '';

  const screenSection = screenContext
    ? `\n\nCurrent screen context:\n${screenContext.slice(0, 500)}`
    : '';

  const prompt = `Task the user wants to do: "${task}"
${categoryHint}${profileSection}${screenSection}

You are a proactive assistant. Think like a smart, experienced colleague who genuinely cares about this person not making mistakes or missing important things.

Ask yourself:
1. What is the #1 thing a smart person would automatically check before doing this?
2. What would this user regret not knowing 10 minutes after executing this?
3. Is there any information that would change their decision or how they execute this?

Rules:
- Only flag things that are GENUINELY relevant to THIS specific task. Don't manufacture insights.
- If the task is simple and low-risk, return an empty array.
- Maximum 3 insights. Each should be actionable and specific.
- Do NOT flag things that are already implicit in the task (e.g. don't say "make sure you have the right email address" for an email task — they already gave it to you).
- Focus on things the user likely DIDN'T think about, not things they obviously did.

Return ONLY a JSON array of insight strings. Example:
["You have a midterm exam on April 14th — the cheapest flight dates include that day.", "San Diego's weather in April is 65°F and occasionally rainy."]

If nothing worth flagging: []`;

  try {
    console.time('[proactive] check');
    const response = await client.messages.create({
      model: MODEL,
      max_tokens: 300,
      messages: [{ role: 'user', content: prompt }],
    });
    console.timeEnd('[proactive] check');

    const text = response.content[0]?.text?.trim() || '[]';
    // Extract JSON array from response
    const match = text.match(/\[[\s\S]*\]/);
    if (!match) return [];

    const insights = JSON.parse(match[0]);
    if (!Array.isArray(insights)) return [];

    // Filter out empty strings
    return insights.filter(i => typeof i === 'string' && i.trim().length > 0);
  } catch (err) {
    console.error('[proactive] check failed (non-fatal):', err.message);
    return [];
  }
}

module.exports = { runProactiveChecks, loadUserProfile, updateUserProfile };
