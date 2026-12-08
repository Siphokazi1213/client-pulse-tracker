"use client";

import React, { useEffect, useState } from "react";
import { User } from "@supabase/supabase-js";
import { supabase } from "@/lib/supabase";
import { Briefcase, Lock, Mail, Loader2 } from "lucide-react";

interface AuthWrapperProps {
  children: (user: User, signOut: () => Promise<void>) => React.ReactNode;
}

export default function AuthWrapper({ children }: AuthWrapperProps) {
  const [user, setUser] = useState<User | null>(null);
  const [initializing, setInitializing] = useState(true);

  const [isSignUp, setIsSignUp] = useState(false);
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [authLoading, setAuthLoading] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [infoMessage, setInfoMessage] = useState<string | null>(null);

  useEffect(() => {
    let mounted = true;

    supabase.auth.getSession().then(({ data: { session } }) => {
      if (!mounted) return;
      setUser(session?.user ?? null);
      setInitializing(false);
    });

    const {
      data: { subscription },
    } = supabase.auth.onAuthStateChange((_event, session) => {
      if (!mounted) return;
      setUser(session?.user ?? null);
    });

    return () => {
      mounted = false;
      subscription.unsubscribe();
    };
  }, []);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setErrorMessage(null);
    setInfoMessage(null);
    setAuthLoading(true);

    try {
      if (isSignUp) {
        const { data, error } = await supabase.auth.signUp({
          email: email.trim(),
          password,
        });
        if (error) throw error;

        if (data.user && !data.session) {
          setInfoMessage(
            "Account created! Check your email to confirm your address, then sign in."
          );
        }
      } else {
        const { error } = await supabase.auth.signInWithPassword({
          email: email.trim(),
          password,
        });
        if (error) throw error;
      }
    } catch (err: unknown) {
      const msg =
        err instanceof Error
          ? err.message
          : "Authentication failed. Please try again.";
      setErrorMessage(msg);
    } finally {
      setAuthLoading(false);
    }
  };

  const handleSignOut = async () => {
    await supabase.auth.signOut();
    setUser(null);
  };

  if (initializing) {
    return (
      <div className="min-h-screen bg-[#F5F5F7] flex flex-col items-center justify-center p-6 text-[#1D1D1F]">
        <Loader2 className="w-7 h-7 animate-spin text-[#1D1D1F] mb-3" />
        <p className="text-sm font-medium text-[#6E6E73]">
          Loading workspaces...
        </p>
      </div>
    );
  }

  if (user) {
    return <>{children(user, handleSignOut)}</>;
  }

  return (
    <div className="min-h-screen bg-[#F5F5F7] text-[#1D1D1F] flex items-center justify-center p-5 antialiased">
      <div className="w-full max-w-md bg-white rounded-3xl p-8 border border-black/[0.06] shadow-[0_12px_36px_rgba(0,0,0,0.06)] space-y-6">
        <div className="space-y-2 text-center">
          <div className="w-12 h-12 rounded-2xl bg-[#1D1D1F] text-white flex items-center justify-center mx-auto font-bold text-base tracking-tight">
            BO
          </div>
          <h1 className="text-xl font-semibold tracking-tight text-[#1D1D1F]">
            Business Ops Tracker
          </h1>
          <p className="text-xs text-[#6E6E73]">
            {isSignUp
              ? "Create your account to set up and manage your business workspaces."
              : "Sign in to manage company workspaces, billing, payroll, and expenses."}
          </p>
        </div>

        <div className="grid grid-cols-2 p-1 rounded-full bg-[#F5F5F7] border border-black/[0.05]">
          <button
            type="button"
            onClick={() => {
              setIsSignUp(false);
              setErrorMessage(null);
              setInfoMessage(null);
            }}
            className={`py-1.5 rounded-full text-xs font-semibold transition ${
              !isSignUp
                ? "bg-white text-[#1D1D1F] shadow-sm"
                : "text-[#6E6E73]"
            }`}
          >
            Sign In
          </button>
          <button
            type="button"
            onClick={() => {
              setIsSignUp(true);
              setErrorMessage(null);
              setInfoMessage(null);
            }}
            className={`py-1.5 rounded-full text-xs font-semibold transition ${
              isSignUp
                ? "bg-white text-[#1D1D1F] shadow-sm"
                : "text-[#6E6E73]"
            }`}
          >
            Create Account
          </button>
        </div>

        {errorMessage && (
          <div className="bg-[#FFF5F5] border border-[#FF3B30]/20 text-[#9B1C1C] text-xs rounded-2xl px-4 py-3">
            {errorMessage}
          </div>
        )}

        {infoMessage && (
          <div className="bg-[#34C759]/10 border border-[#34C759]/25 text-[#248A3D] text-xs rounded-2xl px-4 py-3">
            {infoMessage}
          </div>
        )}

        <form onSubmit={handleSubmit} className="space-y-3.5">
          <div>
            <label className="block text-xs font-medium text-[#6E6E73] mb-1">
              Email Address
            </label>
            <div className="relative">
              <Mail className="w-4 h-4 text-[#86868B] absolute left-3.5 top-3" />
              <input
                type="email"
                required
                placeholder="you@company.co.za"
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl pl-10 pr-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>
          </div>

          <div>
            <label className="block text-xs font-medium text-[#6E6E73] mb-1">
              Password
            </label>
            <div className="relative">
              <Lock className="w-4 h-4 text-[#86868B] absolute left-3.5 top-3" />
              <input
                type="password"
                required
                minLength={6}
                placeholder="Minimum 6 characters"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                className="w-full bg-[#F5F5F7] border border-black/[0.06] rounded-2xl pl-10 pr-3.5 py-2.5 text-sm focus:bg-white focus:border-[#0071E3] focus:outline-none"
              />
            </div>
          </div>

          <button
            type="submit"
            disabled={authLoading}
            className="w-full bg-[#1D1D1F] disabled:opacity-50 text-white py-3 rounded-full font-semibold text-sm hover:bg-black/85 transition flex items-center justify-center gap-2 mt-2"
          >
            {authLoading && <Loader2 className="w-4 h-4 animate-spin" />}
            {isSignUp ? "Create Account" : "Sign In"}
          </button>
        </form>
      </div>
    </div>
  );
}