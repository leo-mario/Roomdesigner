import { z } from "zod";
import { GraphError, odataString, type GraphPage } from "../graph.js";
import { compact, json } from "../format.js";
import { handler, PAGE_TOKEN_DESC, type ToolContext } from "./common.js";

interface GraphPerson {
  displayName?: string;
  scoredEmailAddresses?: { address?: string; relevanceScore?: number }[];
  jobTitle?: string;
  companyName?: string;
  department?: string;
  phones?: { type?: string; number?: string }[];
  personType?: { class?: string; subclass?: string };
}

interface GraphContact {
  id: string;
  displayName?: string;
  givenName?: string;
  surname?: string;
  emailAddresses?: { name?: string; address?: string }[];
  companyName?: string;
  jobTitle?: string;
  mobilePhone?: string;
  businessPhones?: string[];
  homePhones?: string[];
}

const CONTACT_SELECT = "id,displayName,givenName,surname,emailAddresses,companyName,jobTitle,mobilePhone,businessPhones,homePhones";

function shapePerson(p: GraphPerson) {
  return compact({
    name: p.displayName,
    emails: (p.scoredEmailAddresses ?? []).map((e) => e.address).filter((a): a is string => Boolean(a)),
    jobTitle: p.jobTitle,
    company: p.companyName,
    department: p.department,
    phones: (p.phones ?? []).filter((ph) => ph.number).map((ph) => (ph.type ? `${ph.number} (${ph.type})` : ph.number!)),
    kind: p.personType?.subclass,
  });
}

function shapeContact(c: GraphContact) {
  return compact({
    id: c.id,
    name: c.displayName || [c.givenName, c.surname].filter(Boolean).join(" "),
    emails: (c.emailAddresses ?? []).map((e) => e.address).filter((a): a is string => Boolean(a)),
    jobTitle: c.jobTitle,
    company: c.companyName,
    phones: [
      ...(c.mobilePhone ? [`${c.mobilePhone} (mobile)`] : []),
      ...(c.businessPhones ?? []).map((n) => `${n} (business)`),
      ...(c.homePhones ?? []).map((n) => `${n} (home)`),
    ],
    source: "contacts",
  });
}

export function registerContactTools(ctx: ToolContext): void {
  const { server, graph } = ctx;

  async function searchContacts(query: string, top: number) {
    const q = odataString(query);
    const page = await graph.get<GraphPage<GraphContact>>("/me/contacts", {
      query: {
        $filter: `startswith(displayName,${q}) or startswith(givenName,${q}) or startswith(surname,${q})`,
        $select: CONTACT_SELECT,
        $top: top,
      },
    });
    return page.value.map(shapeContact);
  }

  server.registerTool(
    "find_people",
    {
      title: "Find people",
      description:
        "Look up people by name (or part of an email address) to get their email address. Searches the people the user " +
        "communicates with most, then their Outlook contacts. Use this before addressing mail to someone named only by name.",
      inputSchema: {
        query: z.string().min(1).describe('Name or partial address, e.g. "Dana" or "dana@".'),
        top: z.number().int().min(1).max(25).optional().describe("Max results (default 10)."),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    handler(ctx, async ({ query, top }) => {
      const q = query.replace(/"/g, "").trim();
      if (!q) throw new Error("Give a name or address to search for.");
      const limit = top ?? 10;
      try {
        const page = await graph.get<GraphPage<GraphPerson>>("/me/people", {
          query: {
            $search: `"${q}"`,
            $top: limit,
            $select: "displayName,scoredEmailAddresses,jobTitle,companyName,department,phones,personType",
          },
        });
        const people = page.value.filter((p) => p.scoredEmailAddresses?.some((e) => e.address)).map(shapePerson);
        if (people.length > 0) return json({ count: people.length, people });
      } catch (err) {
        // The People API isn't available for every account; fall back to the contact list.
        if (!(err instanceof GraphError) || ![400, 403, 404, 501].includes(err.status)) throw err;
      }
      const contacts = await searchContacts(q, limit);
      return json({ count: contacts.length, people: contacts });
    }),
  );

  server.registerTool(
    "list_contacts",
    {
      title: "List contacts",
      description: "List the user's Outlook contacts alphabetically, optionally only names starting with some text.",
      inputSchema: {
        startsWith: z.string().optional().describe("Only contacts whose name starts with this."),
        top: z.number().int().min(1).max(100).optional().describe("Max contacts per page (default 50)."),
        pageToken: z.string().optional().describe(PAGE_TOKEN_DESC),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    handler(ctx, async ({ startsWith, top, pageToken }) => {
      let page: GraphPage<GraphContact>;
      if (pageToken) {
        page = await graph.get<GraphPage<GraphContact>>(pageToken);
      } else {
        const prefix = startsWith?.trim();
        const q = prefix ? odataString(prefix) : undefined;
        page = await graph.get<GraphPage<GraphContact>>("/me/contacts", {
          query: {
            $select: CONTACT_SELECT,
            $orderby: "displayName",
            $top: top ?? 50,
            $filter: q ? `startswith(displayName,${q}) or startswith(givenName,${q}) or startswith(surname,${q})` : undefined,
          },
        });
      }
      const contacts = page.value.map(shapeContact);
      return json(compact({ count: contacts.length, contacts, nextPageToken: page["@odata.nextLink"] }));
    }),
  );
}
