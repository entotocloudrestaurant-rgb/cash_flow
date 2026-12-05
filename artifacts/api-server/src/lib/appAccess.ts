import { clerkClient, getAuth } from "@clerk/express";
import { and, eq } from "drizzle-orm";
import type { Request, Response } from "express";
import { appUsersTable, db, type AppUser } from "@workspace/db";

export const APP_ROLES = ["SUPER_USER", "MAIN_CASHIER", "CASHIER"] as const;
export type AppRole = (typeof APP_ROLES)[number];

export async function requireAppUser(
  req: Request,
  res: Response,
  allowedRoles?: readonly AppRole[],
): Promise<AppUser | null> {
  const { userId } = getAuth(req);
  if (!userId) {
    res.status(401).json({ error: "Please sign in to continue." });
    return null;
  }

  const clerkUser = await clerkClient.users.getUser(userId);
  const email =
    clerkUser.primaryEmailAddress?.emailAddress?.trim().toLowerCase() ??
    clerkUser.emailAddresses[0]?.emailAddress?.trim().toLowerCase();
  if (!email) {
    res.status(403).json({ error: "Your account does not have an email address." });
    return null;
  }

  let [profile] = await db
    .select()
    .from(appUsersTable)
    .where(eq(appUsersTable.email, email))
    .limit(1);

  const initialAdminEmail = process.env.INITIAL_SUPER_USER_EMAIL?.trim().toLowerCase();
  if (!profile && initialAdminEmail && email === initialAdminEmail) {
    [profile] = await db
      .insert(appUsersTable)
      .values({
        email,
        displayName: displayName(clerkUser.firstName, clerkUser.lastName, email),
        role: "SUPER_USER",
        active: true,
        clerkUserId: userId,
        lastActiveAt: new Date(),
      })
      .onConflictDoNothing({ target: appUsersTable.email })
      .returning();

    if (!profile) {
      [profile] = await db
        .select()
        .from(appUsersTable)
        .where(eq(appUsersTable.email, email))
        .limit(1);
    }
  }

  if (!profile || !profile.active) {
    res.status(403).json({
      error: "This account has not been granted access to Daily Cash Log.",
    });
    return null;
  }

  if (profile.clerkUserId && profile.clerkUserId !== userId) {
    res.status(403).json({
      error: "This email is linked to a different sign-in account. Contact a Super User.",
    });
    return null;
  }

  const [updatedProfile] = await db
    .update(appUsersTable)
    .set({
      clerkUserId: userId,
      displayName: displayName(clerkUser.firstName, clerkUser.lastName, email),
      lastActiveAt: new Date(),
      updatedAt: new Date(),
    })
    .where(and(eq(appUsersTable.id, profile.id), eq(appUsersTable.active, true)))
    .returning();
  if (!updatedProfile) {
    res.status(403).json({
      error: "This account has not been granted access to Daily Cash Log.",
    });
    return null;
  }

  if (allowedRoles && !allowedRoles.includes(updatedProfile.role as AppRole)) {
    res.status(403).json({
      error: "Your role does not have permission to perform this action.",
    });
    return null;
  }

  return updatedProfile;
}

export function roleOf(user: AppUser): AppRole {
  return user.role as AppRole;
}

function displayName(
  firstName: string | null,
  lastName: string | null,
  email: string,
): string {
  return [firstName, lastName].filter(Boolean).join(" ").trim() || email;
}
