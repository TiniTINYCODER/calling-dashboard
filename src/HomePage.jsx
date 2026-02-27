import { useNavigate } from "react-router-dom";

export default function HomePage() {
    const navigate = useNavigate();

    const cards = [
        {
            title: "Dashboard",
            subtitle: "View calling metrics, segment analysis & performance",
            icon: "📊",
            gradient: "linear-gradient(135deg, #6366F1, #8B5CF6)",
            shadow: "rgba(99,102,241,0.35)",
            onClick: () => navigate("/dashboard"),
        },
        {
            title: "Month on Month Analysis",
            subtitle: "Compare calling trends across months",
            icon: "📅",
            gradient: "linear-gradient(135deg, #0EA5E9, #06B6D4)",
            shadow: "rgba(14,165,233,0.35)",
            onClick: () => navigate("/mom-analysis"),
        },
    ];

    return (
        <div style={{ minHeight: "100vh", background: "linear-gradient(160deg, #0F172A 0%, #1E293B 50%, #0F172A 100%)", fontFamily: "'Inter','Segoe UI',sans-serif", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", padding: 32 }}>
            <style>{`
                @keyframes fadeUp { from{opacity:0;transform:translateY(24px)} to{opacity:1;transform:translateY(0)} }
                @keyframes float { 0%,100%{transform:translateY(0)} 50%{transform:translateY(-8px)} }
                @keyframes shimmer { 0%{background-position:-200% 0} 100%{background-position:200% 0} }
                .home-card { transition: all 0.3s cubic-bezier(.4,0,.2,1); cursor: pointer; position: relative; overflow: hidden; }
                .home-card:hover { transform: translateY(-8px) scale(1.02); }
                .home-card::before { content: ''; position: absolute; inset: 0; border-radius: 24px; padding: 2px; background: linear-gradient(135deg, rgba(255,255,255,0.2), rgba(255,255,255,0.05)); -webkit-mask: linear-gradient(#fff 0 0) content-box, linear-gradient(#fff 0 0); -webkit-mask-composite: xor; mask-composite: exclude; pointer-events: none; }
                .home-card::after { content: ''; position: absolute; top: -50%; left: -50%; width: 200%; height: 200%; background: radial-gradient(circle, rgba(255,255,255,0.08) 0%, transparent 60%); opacity: 0; transition: opacity 0.4s; pointer-events: none; }
                .home-card:hover::after { opacity: 1; }
            `}</style>

            {/* Glowing orbs background */}
            <div style={{ position: "fixed", inset: 0, overflow: "hidden", pointerEvents: "none", zIndex: 0 }}>
                <div style={{ position: "absolute", top: "10%", left: "15%", width: 400, height: 400, borderRadius: "50%", background: "radial-gradient(circle, rgba(99,102,241,0.15) 0%, transparent 70%)", filter: "blur(60px)" }} />
                <div style={{ position: "absolute", bottom: "10%", right: "15%", width: 350, height: 350, borderRadius: "50%", background: "radial-gradient(circle, rgba(14,165,233,0.12) 0%, transparent 70%)", filter: "blur(60px)" }} />
            </div>

            <div style={{ position: "relative", zIndex: 1, textAlign: "center", maxWidth: 800, width: "100%" }}>
                {/* Logo & Title */}
                <div style={{ animation: "fadeUp 0.6s ease", marginBottom: 56 }}>
                    <div style={{ width: 72, height: 72, borderRadius: 20, background: "linear-gradient(135deg,#6366F1,#8B5CF6)", display: "inline-flex", alignItems: "center", justifyContent: "center", fontSize: 34, boxShadow: "0 8px 32px rgba(99,102,241,0.3)", marginBottom: 20 }}>📞</div>
                    <h1 style={{ fontSize: 40, fontWeight: 800, color: "#F8FAFC", letterSpacing: "-0.03em", margin: "0 0 12px", lineHeight: 1.1 }}>
                        Customer Care
                        <span style={{ display: "block", background: "linear-gradient(90deg,#818CF8,#22D3EE)", WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent" }}>Calling Analytics</span>
                    </h1>
                    <p style={{ fontSize: 16, color: "#94A3B8", fontWeight: 400, margin: 0, lineHeight: 1.6 }}>
                        Choose your analysis module below
                    </p>
                </div>

                {/* Navigation Cards */}
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 28 }}>
                    {cards.map((card, i) => (
                        <div
                            key={card.title}
                            className="home-card"
                            onClick={card.onClick}
                            style={{
                                background: "rgba(30,41,59,0.7)",
                                backdropFilter: "blur(20px)",
                                WebkitBackdropFilter: "blur(20px)",
                                borderRadius: 24,
                                padding: "44px 36px",
                                boxShadow: `0 4px 40px rgba(0,0,0,0.3), inset 0 1px 0 rgba(255,255,255,0.06)`,
                                animation: `fadeUp 0.6s ease ${0.15 + i * 0.12}s both`,
                                textAlign: "left",
                            }}
                        >
                            {/* Icon */}
                            <div style={{
                                width: 64, height: 64, borderRadius: 18,
                                background: card.gradient,
                                display: "flex", alignItems: "center", justifyContent: "center",
                                fontSize: 30, marginBottom: 24,
                                boxShadow: `0 8px 28px ${card.shadow}`,
                            }}>{card.icon}</div>

                            {/* Title */}
                            <div style={{ fontSize: 22, fontWeight: 800, color: "#F1F5F9", letterSpacing: "-0.02em", marginBottom: 8 }}>
                                {card.title}
                            </div>

                            {/* Subtitle */}
                            <div style={{ fontSize: 14, color: "#94A3B8", lineHeight: 1.6, marginBottom: 28 }}>
                                {card.subtitle}
                            </div>

                            {/* CTA */}
                            <div style={{
                                display: "inline-flex", alignItems: "center", gap: 8,
                                padding: "10px 22px", borderRadius: 12,
                                background: card.gradient,
                                color: "#fff", fontSize: 13, fontWeight: 700,
                                boxShadow: `0 4px 16px ${card.shadow}`,
                                letterSpacing: "0.01em",
                            }}>
                                Open →
                            </div>
                        </div>
                    ))}
                </div>

                {/* Footer */}
                <div style={{ marginTop: 56, animation: "fadeUp 0.6s ease 0.5s both" }}>
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}>
                        <div style={{ width: 7, height: 7, borderRadius: "50%", background: "#22C55E", boxShadow: "0 0 8px #22C55E" }} />
                        <span style={{ fontSize: 12, color: "#64748B", fontWeight: 500 }}>System Online</span>
                    </div>
                </div>
            </div>
        </div>
    );
}
