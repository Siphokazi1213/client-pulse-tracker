"use client";

import AuthWrapper from "@/components/AuthWrapper";
import BusinessTrackerApp from "@/components/BusinessTrackerApp";

export default function HomePage() {
  return (
    <AuthWrapper>
      {(user, signOut) => (
        <BusinessTrackerApp
          userId={user.id}
          userEmail={user.email ?? ""}
          onSignOut={signOut}
        />
      )}
    </AuthWrapper>
  );
}