"use client";

import {
  CheckCircle2,
  FileText,
  Layers3,
  MessageCircle,
  PenTool,
  Star,
} from "lucide-react";

type Service = {
  title: string;
  description: string;
  points: string[];
  cta: string;
};

type PortfolioItem = {
  title: string;
  category: string;
  result: string;
};

const WHATSAPP_NUMBER = "6285161795577";

const SERVICES: Service[] = [
  {
    title: "Joki Tulis",
    description:
      "Bantu tugas dan penulisan dengan hasil yang rapi, cepat, dan siap dipakai.",
    points: [
      "Makalah & artikel",
      "Abstrak & daftar pustaka",
      "Parafrase & proofreading",
    ],
    cta: "Tanya Joki Tulis",
  },
  {
    title: "Design Service",
    description:
      "Jasa desain untuk kebutuhan konten, promosi, presentasi, dan tampilan visual lainnya.",
    points: ["Feed & story design", "Poster & banner", "Slide / PPT design"],
    cta: "Tanya Design",
  },
  {
    title: "Figma UI/UX",
    description:
      "Tampilan landing page, dashboard, atau aplikasi yang lebih clean dan enak dilihat.",
    points: ["Landing page UI", "Dashboard layout", "Mobile app wireframe"],
    cta: "Tanya UI/UX",
  },
];

const PORTFOLIO: PortfolioItem[] = [
  {
    title: "Landing Page Premium Store",
    category: "UI/UX",
    result: "Tampilan produk lebih rapi dan order langsung ke WhatsApp.",
  },
  {
    title: "Academic Task Layout",
    category: "Joki Tulis",
    result: "Dokumen lebih terstruktur dan gampang dipahami client.",
  },
  {
    title: "Promo Design Pack",
    category: "Design",
    result: "Visual promosi lebih clean, konsisten, dan terlihat profesional.",
  },
  {
    title: "Mini Service Hub",
    category: "UI/UX",
    result: "Semua layanan dikumpulkan dalam satu halaman biar lebih trusted.",
  },
];

function buildWhatsAppLink(message: string) {
  return `https://wa.me/${WHATSAPP_NUMBER}?text=${encodeURIComponent(message)}`;
}

function ServiceCard({ service }: { service: Service }) {
  return (
    <article className="rounded-[24px] border border-white/10 bg-white/[0.04] p-5 transition hover:-translate-y-1 hover:border-white/20">
      <h3 className="text-xl font-semibold">{service.title}</h3>
      <p className="mt-3 text-sm leading-6 text-white/65">
        {service.description}
      </p>
      <div className="mt-5 space-y-2">
        {service.points.map((point) => (
          <div
            key={`${service.title}-${point}`}
            className="flex items-start gap-2 text-sm text-white/75"
          >
            <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-white/60" />
            <span>{point}</span>
          </div>
        ))}
      </div>
      <a
        href={buildWhatsAppLink(
          `Halo kak, aku mau tanya soal ${service.title}. Masih available?`,
        )}
        target="_blank"
        rel="noreferrer"
        className="mt-6 inline-flex rounded-2xl border border-white/10 bg-white/5 px-4 py-3 text-sm font-medium text-white transition hover:bg-white/10"
      >
        {service.cta}
      </a>
    </article>
  );
}

function PortfolioCard({ item }: { item: PortfolioItem }) {
  return (
    <article className="rounded-[24px] border border-white/10 bg-gradient-to-b from-white/[0.05] to-white/[0.02] p-5">
      <p className="text-xs uppercase tracking-[0.2em] text-white/40">
        {item.category}
      </p>
      <h3 className="mt-3 text-lg font-semibold">{item.title}</h3>
      <p className="mt-3 text-sm leading-6 text-white/65">{item.result}</p>
    </article>
  );
}

export default function ServiceShowcaseDemo() {
  return (
    <main className="min-h-screen bg-neutral-950 text-white">
      <div className="pointer-events-none fixed bottom-4 right-4 z-50 rounded border border-white/15 bg-black/65 px-3 py-2 text-xs font-black uppercase text-white/65 backdrop-blur">
        demo by mowen.solutions
      </div>

      <section className="mx-auto max-w-7xl px-4 py-8 sm:px-6 lg:px-8">
        <div className="overflow-hidden rounded-[32px] border border-white/10 bg-gradient-to-br from-neutral-900 via-neutral-950 to-black shadow-2xl">
          <div className="border-b border-white/10 bg-[radial-gradient(circle_at_top_left,_rgba(255,255,255,0.08),_transparent_25%),radial-gradient(circle_at_top_right,_rgba(99,102,241,0.15),_transparent_28%)] px-6 py-10 sm:px-8 lg:px-10">
            <div className="grid gap-10 lg:grid-cols-[1.2fr_0.8fr] lg:items-end">
              <div>
                <div className="mb-4 inline-flex items-center gap-2 rounded-full border border-white/10 bg-white/5 px-3 py-1 text-sm text-white/80">
                  <Star className="h-4 w-4" />
                  Demo landing page jasa
                </div>
                <h1 className="max-w-3xl text-3xl font-bold tracking-tight sm:text-4xl lg:text-5xl">
                  Semua layanan ditampilin lebih rapi, profesional, dan gampang
                  di-order.
                </h1>
                <p className="mt-4 max-w-2xl text-sm leading-6 text-white/70 sm:text-base">
                  Demo ini cocok buat akun jasa yang jual banyak service
                  sekaligus, seperti joki tulis, design, dan Figma UI/UX.
                  Visitor langsung paham layanan yang tersedia, lihat contoh
                  portfolio, lalu order ke WhatsApp tanpa ribet.
                </p>
                <div className="mt-6 flex flex-wrap gap-3 text-sm text-white/75">
                  <div className="rounded-2xl border border-white/10 bg-white/5 px-4 py-2">
                    Semua layanan dalam 1 halaman
                  </div>
                  <div className="rounded-2xl border border-white/10 bg-white/5 px-4 py-2">
                    Lebih trusted untuk client baru
                  </div>
                  <div className="rounded-2xl border border-white/10 bg-white/5 px-4 py-2">
                    Order langsung ke WhatsApp
                  </div>
                </div>
              </div>

              <div className="rounded-[28px] border border-white/10 bg-white/[0.04] p-5 sm:p-6">
                <p className="text-sm font-medium text-white/85">
                  Cocok untuk:
                </p>
                <div className="mt-4 space-y-3 text-sm text-white/70">
                  <div className="flex items-start gap-3 rounded-2xl border border-white/10 bg-black/20 px-4 py-3">
                    <FileText className="mt-0.5 h-4 w-4 shrink-0 text-white/60" />
                    <span>
                      Jasa tugas, artikel, abstrak, dan kebutuhan akademik
                      lainnya
                    </span>
                  </div>
                  <div className="flex items-start gap-3 rounded-2xl border border-white/10 bg-black/20 px-4 py-3">
                    <PenTool className="mt-0.5 h-4 w-4 shrink-0 text-white/60" />
                    <span>
                      Jasa desain konten, poster, banner, dan presentasi
                    </span>
                  </div>
                  <div className="flex items-start gap-3 rounded-2xl border border-white/10 bg-black/20 px-4 py-3">
                    <Layers3 className="mt-0.5 h-4 w-4 shrink-0 text-white/60" />
                    <span>
                      Jasa UI/UX, landing page, dashboard, dan mobile wireframe
                    </span>
                  </div>
                </div>
                <a
                  href={buildWhatsAppLink(
                    "Halo kak, aku tertarik bikin website jasa seperti demo ini. Bisa dibantu?",
                  )}
                  target="_blank"
                  rel="noreferrer"
                  className="mt-6 inline-flex w-full items-center justify-center gap-2 rounded-2xl bg-white px-5 py-3 font-medium text-neutral-950 transition hover:scale-[1.01]"
                >
                  <MessageCircle className="h-5 w-5" />
                  Tanya soal demo ini
                </a>
              </div>
            </div>
          </div>

          <div className="px-6 py-10 sm:px-8 lg:px-10">
            <div className="mb-6 flex items-center gap-3">
              <Layers3 className="h-5 w-5 text-white/70" />
              <h2 className="text-2xl font-semibold">Layanan</h2>
            </div>

            <div className="grid gap-4 lg:grid-cols-3">
              {SERVICES.map((service) => (
                <ServiceCard key={service.title} service={service} />
              ))}
            </div>
          </div>

          <div className="border-t border-white/10 px-6 py-10 sm:px-8 lg:px-10">
            <div className="mb-6 flex items-center gap-3">
              <Star className="h-5 w-5 text-white/70" />
              <h2 className="text-2xl font-semibold">Portfolio Preview</h2>
            </div>

            <div className="grid gap-4 md:grid-cols-2 xl:grid-cols-4">
              {PORTFOLIO.map((item) => (
                <PortfolioCard
                  key={`${item.category}-${item.title}`}
                  item={item}
                />
              ))}
            </div>
          </div>

          <div className="border-t border-white/10 px-6 py-10 sm:px-8 lg:px-10">
            <div className="flex flex-col gap-6 rounded-[28px] border border-white/10 bg-white/[0.04] p-6 sm:flex-row sm:items-center sm:justify-between">
              <div>
                <p className="text-sm uppercase tracking-[0.2em] text-white/40">
                  Call to action
                </p>
                <h2 className="mt-2 text-2xl font-semibold">
                  Kalau mau, versi ini bisa disesuaikan dengan jasa kakak.
                </h2>
                <p className="mt-2 max-w-2xl text-sm leading-6 text-white/65">
                  Tinggal ganti layanan, portfolio, warna, dan arah order.
                  Cocok buat bikin akun jasa jadi terlihat lebih rapi, lebih
                  jelas, dan lebih gampang closing.
                </p>
              </div>
              <a
                href={buildWhatsAppLink(
                  "Halo kak, aku tertarik dibuatkan website jasa seperti demo ini. Bisa dibantu?",
                )}
                target="_blank"
                rel="noreferrer"
                className="inline-flex items-center justify-center gap-2 rounded-2xl bg-white px-5 py-3 font-medium text-neutral-950 transition hover:scale-[1.02]"
              >
                <MessageCircle className="h-5 w-5" />
                Order versi custom
              </a>
            </div>
          </div>
        </div>
      </section>
    </main>
  );
}
