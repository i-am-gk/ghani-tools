"use client";

import { useEffect, useState } from "react";
import { Download, QrCode, Wifi, Mail, Link2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import { downloadBlob } from "@/lib/helpers";

type QrTab = "text" | "wifi" | "contact";
type ErrorLevel = "M" | "Q" | "H";

function escapeWifi(s: string): string {
  return s.replace(/([\\;,:"])/g, "\\$1");
}

export default function QrCodePage() {
  const [tab, setTab] = useState<QrTab>("text");
  const [textValue, setTextValue] = useState("https://ghani-tools.vercel.app");

  // Wi-Fi fields
  const [ssid, setSsid] = useState("");
  const [wifiPass, setWifiPass] = useState("");
  const [wifiEnc, setWifiEnc] = useState<"WPA" | "WEP" | "nopass">("WPA");

  // Contact / Email / Phone fields
  const [contactKind, setContactKind] = useState<"email" | "phone">("email");
  const [contactVal, setContactVal] = useState("");

  // Style options
  const [size, setSize] = useState<256 | 512 | 1024>(512);
  const [fgColor, setFgColor] = useState("#1C1917");
  const [bgColor, setBgColor] = useState("#FFFFFF");
  const [ecLevel, setEcLevel] = useState<ErrorLevel>("M");
  const [caption, setCaption] = useState("");

  const [pngUrl, setPngUrl] = useState("");
  const [svgMarkup, setSvgMarkup] = useState("");
  const [error, setError] = useState("");

  const payload = (() => {
    if (tab === "text") return textValue.trim();
    if (tab === "wifi") {
      if (!ssid.trim()) return "";
      const p = wifiEnc === "nopass" ? "" : escapeWifi(wifiPass);
      return `WIFI:T:${wifiEnc};S:${escapeWifi(ssid.trim())};P:${p};;`;
    }
    if (!contactVal.trim()) return "";
    return contactKind === "email" ? `mailto:${contactVal.trim()}` : `tel:${contactVal.trim()}`;
  })();

  useEffect(() => {
    let cancelled = false;
    async function generate() {
      if (!payload) {
        setPngUrl("");
        setSvgMarkup("");
        setError("");
        return;
      }
      setError("");
      try {
        const QRCode = (await import("qrcode")).default;
        const basePng = await QRCode.toDataURL(payload, {
          width: size,
          margin: 2,
          errorCorrectionLevel: ecLevel,
          color: { dark: fgColor, light: bgColor },
        });
        const svg = await QRCode.toString(payload, {
          type: "svg",
          margin: 2,
          errorCorrectionLevel: ecLevel,
          color: { dark: fgColor, light: bgColor },
        });

        let finalPng = basePng;
        const cleanCaption = caption.trim();
        if (cleanCaption) {
          const img = await new Promise<HTMLImageElement>((resolve, reject) => {
            const el = new Image();
            el.onload = () => resolve(el);
            el.onerror = reject;
            el.src = basePng;
          });
          const extraH = Math.round(size * 0.12);
          const canvas = document.createElement("canvas");
          canvas.width = size;
          canvas.height = size + extraH;
          const ctx = canvas.getContext("2d");
          if (ctx) {
            ctx.fillStyle = bgColor;
            ctx.fillRect(0, 0, canvas.width, canvas.height);
            ctx.drawImage(img, 0, 0, size, size);
            ctx.fillStyle = fgColor;
            ctx.font = `600 ${Math.max(14, Math.round(size * 0.045))}px -apple-system, BlinkMacSystemFont, "Segoe UI", Arial, sans-serif`;
            ctx.textAlign = "center";
            ctx.textBaseline = "middle";
            ctx.fillText(cleanCaption, size / 2, size + extraH * 0.45, size - 24);
            finalPng = canvas.toDataURL("image/png");
          }
        }

        if (!cancelled) {
          setPngUrl(finalPng);
          setSvgMarkup(svg);
        }
      } catch (e) {
        console.error(e);
        if (!cancelled) {
          setError("Could not generate QR code for this input. Try shortening the text.");
        }
      }
    }
    generate();
    return () => {
      cancelled = true;
    };
  }, [payload, size, fgColor, bgColor, ecLevel, caption]);

  async function downloadPng() {
    if (!pngUrl) return;
    const blob = await (await fetch(pngUrl)).blob();
    downloadBlob(blob, "qr-code.png");
  }

  function downloadSvg() {
    if (!svgMarkup) return;
    downloadBlob(
      new Blob([svgMarkup], { type: "image/svg+xml;charset=utf-8" }),
      "qr-code.svg"
    );
  }

  return (
    <ToolLayout
      title="QR Code Generator"
      description="Create crisp, scannable QR codes for links, text, Wi-Fi networks, email, or phone numbers — download as PNG or vector SVG."
    >
      <div className="grid gap-6 lg:grid-cols-[1.15fr_0.85fr] items-start">
        <div className="space-y-4">
          <div className="rounded-2xl border border-stone-200 bg-white p-4 space-y-4">
            <div className="flex flex-wrap gap-2">
              {[
                { id: "text" as QrTab, label: "Link / Text", icon: Link2 },
                { id: "wifi" as QrTab, label: "Wi-Fi", icon: Wifi },
                { id: "contact" as QrTab, label: "Email / Phone", icon: Mail },
              ].map((t) => {
                const Icon = t.icon;
                return (
                  <button
                    key={t.id}
                    type="button"
                    onClick={() => setTab(t.id)}
                    className={`inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs sm:text-sm font-medium ${
                      tab === t.id
                        ? "bg-orange-600 text-white shadow-sm"
                        : "bg-stone-100 text-stone-700 hover:bg-stone-200"
                    }`}
                  >
                    <Icon className="w-4 h-4" /> {t.label}
                  </button>
                );
              })}
            </div>

            {tab === "text" && (
              <label className="block text-xs font-medium text-stone-600">
                URL or text
                <textarea
                  rows={3}
                  value={textValue}
                  onChange={(e) => setTextValue(e.target.value)}
                  placeholder="https://example.com or any text…"
                  className="mt-1.5 w-full rounded-xl border border-stone-300 px-3 py-2.5 text-sm text-stone-900 focus:outline-none focus:ring-2 focus:ring-orange-500"
                />
              </label>
            )}

            {tab === "wifi" && (
              <div className="space-y-3">
                <label className="block text-xs font-medium text-stone-600">
                  Wi-Fi Network Name (SSID)
                  <input
                    type="text"
                    value={ssid}
                    onChange={(e) => setSsid(e.target.value)}
                    placeholder="e.g. Campus-WiFi"
                    className="mt-1 w-full rounded-xl border border-stone-300 px-3 py-2 text-sm text-stone-900 focus:outline-none focus:ring-2 focus:ring-orange-500"
                  />
                </label>
                <div className="grid gap-3 sm:grid-cols-2">
                  <label className="block text-xs font-medium text-stone-600">
                    Password
                    <input
                      type="text"
                      value={wifiPass}
                      disabled={wifiEnc === "nopass"}
                      onChange={(e) => setWifiPass(e.target.value)}
                      placeholder="Wi-Fi password"
                      className="mt-1 w-full rounded-xl border border-stone-300 px-3 py-2 text-sm text-stone-900 disabled:bg-stone-100"
                    />
                  </label>
                  <label className="block text-xs font-medium text-stone-600">
                    Security
                    <select
                      value={wifiEnc}
                      onChange={(e) => setWifiEnc(e.target.value as "WPA" | "WEP" | "nopass")}
                      className="mt-1 w-full rounded-xl border border-stone-300 bg-white px-3 py-2 text-sm text-stone-900"
                    >
                      <option value="WPA">WPA / WPA2 / WPA3</option>
                      <option value="WEP">WEP</option>
                      <option value="nopass">No password (Open)</option>
                    </select>
                  </label>
                </div>
              </div>
            )}

            {tab === "contact" && (
              <div className="grid gap-3 sm:grid-cols-[140px_1fr]">
                <label className="block text-xs font-medium text-stone-600">
                  Type
                  <select
                    value={contactKind}
                    onChange={(e) => setContactKind(e.target.value as "email" | "phone")}
                    className="mt-1 w-full rounded-xl border border-stone-300 bg-white px-3 py-2 text-sm text-stone-900"
                  >
                    <option value="email">Email</option>
                    <option value="phone">Phone</option>
                  </select>
                </label>
                <label className="block text-xs font-medium text-stone-600">
                  {contactKind === "email" ? "Email address" : "Phone number"}
                  <input
                    type="text"
                    value={contactVal}
                    onChange={(e) => setContactVal(e.target.value)}
                    placeholder={contactKind === "email" ? "name@example.com" : "+92 300 1234567"}
                    className="mt-1 w-full rounded-xl border border-stone-300 px-3 py-2 text-sm text-stone-900 focus:outline-none focus:ring-2 focus:ring-orange-500"
                  />
                </label>
              </div>
            )}
          </div>

          <div className="rounded-2xl border border-stone-200 bg-white p-4 space-y-3">
            <p className="text-xs font-semibold text-stone-700">Appearance</p>
            <div className="grid gap-3 sm:grid-cols-2">
              <label className="text-xs text-stone-600 flex flex-col gap-1">
                PNG Size
                <select
                  value={size}
                  onChange={(e) => setSize(Number(e.target.value) as 256 | 512 | 1024)}
                  className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                >
                  <option value={256}>256 × 256 px</option>
                  <option value={512}>512 × 512 px (Recommended)</option>
                  <option value={1024}>1024 × 1024 px (Print HD)</option>
                </select>
              </label>
              <label className="text-xs text-stone-600 flex flex-col gap-1">
                Error Correction
                <select
                  value={ecLevel}
                  onChange={(e) => setEcLevel(e.target.value as ErrorLevel)}
                  className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                >
                  <option value="M">Medium (15%)</option>
                  <option value="Q">Quartile (25%)</option>
                  <option value="H">High (30% — most resilient)</option>
                </select>
              </label>
              <label className="text-xs text-stone-600 flex items-center justify-between rounded-lg border border-stone-200 px-3 py-1.5">
                <span>QR Color</span>
                <input
                  type="color"
                  value={fgColor}
                  onChange={(e) => setFgColor(e.target.value)}
                  className="h-6 w-8 cursor-pointer rounded border-0 bg-transparent"
                />
              </label>
              <label className="text-xs text-stone-600 flex items-center justify-between rounded-lg border border-stone-200 px-3 py-1.5">
                <span>Background</span>
                <input
                  type="color"
                  value={bgColor}
                  onChange={(e) => setBgColor(e.target.value)}
                  className="h-6 w-8 cursor-pointer rounded border-0 bg-transparent"
                />
              </label>
            </div>
            <label className="block text-xs text-stone-600">
              Optional label below QR (included in PNG)
              <input
                type="text"
                value={caption}
                onChange={(e) => setCaption(e.target.value)}
                placeholder="e.g. Scan to open website"
                className="mt-1 w-full rounded-xl border border-stone-300 px-3 py-2 text-sm text-stone-900"
              />
            </label>
          </div>
        </div>

        {/* Live QR preview & download */}
        <div className="rounded-2xl border border-stone-200 bg-white p-5 flex flex-col items-center gap-4">
          {pngUrl ? (
            <>
              {/* eslint-disable-next-line @next/next/no-img-element */}
              <img
                src={pngUrl}
                alt="Generated QR code"
                className="w-60 max-w-full rounded-xl border border-stone-200 shadow-sm"
              />
              <div className="flex flex-wrap justify-center gap-2.5 w-full">
                <button
                  type="button"
                  onClick={downloadPng}
                  className="inline-flex items-center gap-2 rounded-xl bg-orange-600 px-4 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-orange-700"
                >
                  <Download className="w-4 h-4" /> Download PNG
                </button>
                <button
                  type="button"
                  onClick={downloadSvg}
                  className="inline-flex items-center gap-2 rounded-xl border border-stone-300 bg-white px-4 py-2.5 text-sm font-semibold text-stone-800 hover:border-orange-400 hover:text-orange-700"
                >
                  <Download className="w-4 h-4" /> Download SVG
                </button>
              </div>
            </>
          ) : (
            <div className="py-12 text-center text-stone-400">
              <QrCode className="w-12 h-12 mx-auto mb-2 opacity-40" />
              <p className="text-sm">Enter content on the left to generate a QR code</p>
            </div>
          )}
          {error && <p className="text-xs text-red-700">{error}</p>}
        </div>
      </div>
    </ToolLayout>
  );
}
