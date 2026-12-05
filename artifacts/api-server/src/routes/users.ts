import { and, eq } from "drizzle-orm";
import { clerkClient } from "@clerk/express";
import { Router, type IRouter } from "express";
import {
  CreateTeamUserBody,
  CreateTeamUserResponse,
  GetCurrentSessionResponse,
  ListTeamUsersResponse,
  RevokeTeamUserParams,
  RevokeTeamUserResponse,
  UpdateTeamUserBody,
  UpdateTeamUserParams,
  UpdateTeamUserResponse,
} from "@workspace/api-zod";
import type { TeamUser } from "@workspace/api-zod";
import { appUsersTable, db } from "@workspace/db";
import { requireAppUser, type AppRole } from "../lib/appAccess";

const router: IRouter = Router();

router.get("/session", async (req, res): Promise<void> => {
  const user = await requireAppUser(req, res);
  if (!user) return;
  res.json(
    GetCurrentSessionResponse.parse({
      id: user.id,
      email: user.email,
      displayName: user.displayName,
      role: user.role,
    }),
  );
});

router.get("/users", async (req, res): Promise<void> => {
  const currentUser = await requireAppUser(req, res, ["SUPER_USER"]);
  if (!currentUser) return;
  const users = await db
    .select()
    .from(appUsersTable)
    .orderBy(appUsersTable.createdAt);
  res.json(ListTeamUsersResponse.parse(users.map(toTeamUser)));
});

router.post("/users", async (req, res): Promise<void> => {
  const currentUser = await requireAppUser(req, res, ["SUPER_USER"]);
  if (!currentUser) return;
  const body = CreateTeamUserBody.safeParse(req.body);
  if (!body.success) {
    res.status(400).json({ error: body.error.message });
    return;
  }
  const email = body.data.email.trim().toLowerCase();
  const displayName = body.data.displayName.trim();
  const [existingProfile] = await db
    .select()
    .from(appUsersTable)
    .where(eq(appUsersTable.email, email))
    .limit(1);
  if (existingProfile?.clerkUserId) {
    res.status(409).json({ error: "This email already has a sign-in account." });
    return;
  }

  let clerkUser: Awaited<ReturnType<typeof clerkClient.users.createUser>> | undefined;
  let loginCreated = false;
  try {
    const existingClerkUsers = await clerkClient.users.getUserList({
      emailAddress: [email],
      limit: 1,
    });
    clerkUser = existingClerkUsers.data[0];
    if (!clerkUser) {
      clerkUser = await clerkClient.users.createUser({
        emailAddress: [email],
        password: body.data.password,
        firstName: displayName,
      });
      loginCreated = true;
    }
  } catch (error) {
    const codes = clerkErrorCodes(error);
    req.log.warn({ clerkErrorCodes: codes }, "Clerk team sign-in setup failed");
    const passwordRejected = codes.some((code) => code.toLowerCase().includes("password"));
    res.status(passwordRejected ? 400 : 502).json({
      error: passwordRejected
        ? "Clerk rejected this password. Choose a different password that meets the sign-in requirements."
        : "Clerk could not look up or create this sign-in. Please try again.",
    });
    return;
  }
  if (!clerkUser) {
    res.status(502).json({ error: "Clerk could not create or find this sign-in. Please try again." });
    return;
  }

  let created: typeof appUsersTable.$inferSelect | undefined;
  try {
    if (existingProfile) {
      [created] = await db
        .update(appUsersTable)
        .set({
          clerkUserId: clerkUser.id,
          displayName,
          role: body.data.role,
          active: true,
          updatedAt: new Date(),
        })
        .where(eq(appUsersTable.id, existingProfile.id))
        .returning();
    } else {
      [created] = await db
        .insert(appUsersTable)
        .values({
          clerkUserId: clerkUser.id,
          email,
          displayName,
          role: body.data.role,
          active: true,
        })
        .onConflictDoNothing({ target: appUsersTable.email })
        .returning();
    }
  } catch {
    if (loginCreated) await removeClerkUserAfterFailedProvisioning(req, clerkUser.id);
    res.status(500).json({ error: "The team member could not be saved. Please try again." });
    return;
  }

  if (!created) {
    if (loginCreated) await removeClerkUserAfterFailedProvisioning(req, clerkUser.id);
    res.status(409).json({ error: "This email already has app access." });
    return;
  }
  res.status(201).json(CreateTeamUserResponse.parse(toTeamUser(created)));
});

router.patch("/users/:id", async (req, res): Promise<void> => {
  const currentUser = await requireAppUser(req, res, ["SUPER_USER"]);
  if (!currentUser) return;
  const params = UpdateTeamUserParams.safeParse(req.params);
  if (!params.success) {
    res.status(400).json({ error: params.error.message });
    return;
  }
  const body = UpdateTeamUserBody.safeParse(req.body);
  if (!body.success) {
    res.status(400).json({ error: body.error.message });
    return;
  }
  const [target] = await db
    .select()
    .from(appUsersTable)
    .where(eq(appUsersTable.id, params.data.id))
    .limit(1);
  if (!target) {
    res.status(404).json({ error: "User not found." });
    return;
  }
  const nextRole = body.data.role ?? (target.role as AppRole);
  const nextActive = body.data.active ?? target.active;
  if (
    target.active &&
    target.role === "SUPER_USER" &&
    (nextRole !== "SUPER_USER" || !nextActive) &&
    (await activeSuperUserCount()) <= 1
  ) {
    res.status(409).json({ error: "At least one active Super User must remain." });
    return;
  }
  const [updated] = await db
    .update(appUsersTable)
    .set({
      ...(body.data.displayName === undefined
        ? {}
        : { displayName: body.data.displayName.trim() }),
      role: nextRole,
      active: nextActive,
      updatedAt: new Date(),
    })
    .where(eq(appUsersTable.id, params.data.id))
    .returning();
  res.json(UpdateTeamUserResponse.parse(toTeamUser(updated)));
});

router.delete("/users/:id", async (req, res): Promise<void> => {
  const currentUser = await requireAppUser(req, res, ["SUPER_USER"]);
  if (!currentUser) return;
  const params = RevokeTeamUserParams.safeParse(req.params);
  if (!params.success) {
    res.status(400).json({ error: params.error.message });
    return;
  }
  const [target] = await db
    .select()
    .from(appUsersTable)
    .where(eq(appUsersTable.id, params.data.id))
    .limit(1);
  if (!target) {
    res.status(404).json({ error: "User not found." });
    return;
  }
  if (
    target.active &&
    target.role === "SUPER_USER" &&
    (await activeSuperUserCount()) <= 1
  ) {
    res.status(409).json({ error: "At least one active Super User must remain." });
    return;
  }
  await db
    .update(appUsersTable)
    .set({ active: false, updatedAt: new Date() })
    .where(eq(appUsersTable.id, params.data.id));
  res.json(RevokeTeamUserResponse.parse({ message: "User access revoked." }));
});

async function activeSuperUserCount(): Promise<number> {
  const users = await db
    .select({ id: appUsersTable.id })
    .from(appUsersTable)
    .where(
      and(
        eq(appUsersTable.role, "SUPER_USER"),
        eq(appUsersTable.active, true),
      ),
    );
  return users.length;
}

function toTeamUser(user: typeof appUsersTable.$inferSelect): TeamUser {
  return {
    id: user.id,
    email: user.email,
    displayName: user.displayName,
    role: user.role as AppRole,
    active: user.active,
    lastActiveAt: user.lastActiveAt ?? null,
  };
}

function clerkErrorCodes(error: unknown): string[] {
  if (!error || typeof error !== "object" || !("errors" in error) || !Array.isArray(error.errors)) {
    return [];
  }
  return error.errors.flatMap((issue: unknown) => {
    if (issue && typeof issue === "object" && "code" in issue && typeof issue.code === "string") {
      return [issue.code];
    }
    return [];
  });
}

async function removeClerkUserAfterFailedProvisioning(
  req: Parameters<Parameters<typeof router.post>[1]>[0],
  clerkUserId: string,
): Promise<void> {
  try {
    await clerkClient.users.deleteUser(clerkUserId);
  } catch {
    req.log.error({ clerkUserId }, "Failed to remove an unlinked Clerk account");
  }
}

export default router;
