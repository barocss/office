import {useCallback, useEffect, useState} from "react";

export type AppLocale = "ko" | "en";

const STORAGE_KEY = "barocss-office-locale";
const LOCALE_EVENT = "barocss-office-locale-change";

function readInitialLocale(): AppLocale {
    if (typeof window === "undefined") return "ko";
    try {
        const param = new URLSearchParams(window.location.search).get("lang");
        if (param === "en" || param === "ko") return param;
        const saved = window.localStorage.getItem(STORAGE_KEY);
        if (saved === "en" || saved === "ko") return saved;
    } catch {
        // Ignore storage errors
    }
    return "ko";
}

export function setGlobalLocale(next: AppLocale): void {
    if (typeof window === "undefined") return;
    try {
        window.localStorage.setItem(STORAGE_KEY, next);
        document.documentElement.lang = next;
        window.dispatchEvent(new CustomEvent<AppLocale>(LOCALE_EVENT, {detail: next}));
    } catch {
        // Ignore
    }
}

export function useLocale() {
    const [locale, setLocaleState] = useState<AppLocale>(() => readInitialLocale());

    useEffect(() => {
        if (typeof document !== "undefined") document.documentElement.lang = locale;
    }, [locale]);

    useEffect(() => {
        const onChange = (ev: Event) => {
            const detail = (ev as CustomEvent<AppLocale>).detail;
            if (detail === "ko" || detail === "en") setLocaleState(detail);
        };
        window.addEventListener(LOCALE_EVENT, onChange);
        return () => window.removeEventListener(LOCALE_EVENT, onChange);
    }, []);

    const setLocale = useCallback((next: AppLocale) => {
        setLocaleState(next);
        setGlobalLocale(next);
    }, []);

    const toggleLocale = useCallback(() => {
        setLocale(locale === "ko" ? "en" : "ko");
    }, [locale, setLocale]);

    const t = useCallback((ko: string, en: string) => (locale === "en" ? en : ko), [locale]);

    return {locale, setLocale, toggleLocale, t};
}
