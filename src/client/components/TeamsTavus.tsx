import { useEffect, useState, useCallback, useRef } from "react";
import { app, meeting, LiveShareHost, FrameContexts } from "@microsoft/teams-js";
import { LiveShareClient, LiveState } from "@microsoft/live-share";

export default function TeamsTavus() {
  const [isTeams, setIsTeams] = useState(false);
  const [frameContext, setFrameContext] = useState("");
  const [roomUrl, setRoomUrl] = useState("");
  const [sharedRoomUrl, setSharedRoomUrl] = useState("");
  const [conversationId, setConversationId] = useState("");
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [liveShareReady, setLiveShareReady] = useState(false);
  const [context, setContext] = useState("");

  // Live Share States
  const [roomState, setRoomState] = useState<LiveState | null>(null);
  const [muteState, setMuteState] = useState<LiveState | null>(null);
  const [isGlobalMuted, setIsGlobalMuted] = useState(false);

  // Initialize Teams SDK + Live Share
  useEffect(() => {
    const init = async () => {
      try {
        await app.initialize();
        const ctx = await app.getContext();
        const frameCtx = ctx.page?.frameContext ?? "browser";
        setIsTeams(true);
        setFrameContext(frameCtx);

        if (
          frameCtx === FrameContexts.meetingStage ||
          frameCtx === FrameContexts.sidePanel
        ) {
          const host = LiveShareHost.create();
          const liveShare = new LiveShareClient(host);

          const schema = {
            initialObjects: {
              roomState: LiveState,
              muteState: LiveState,
            },
          };
          
          const { container } = await liveShare.joinContainer(schema as any);

          // 1. Setup Room URL Sync
          const rState = container.initialObjects.roomState as LiveState;
          rState.on("stateChanged", (value: unknown) => {
            if (typeof value === "string" && value) setSharedRoomUrl(value);
          });
          await rState.initialize(undefined);
          if (rState.state) setSharedRoomUrl(rState.state as string);
          setRoomState(rState);

          // 2. Setup Global Mute Sync
          const mState = container.initialObjects.muteState as LiveState;
          mState.on("stateChanged", (value: unknown) => {
            setIsGlobalMuted(!!value);
          });
          await mState.initialize(undefined);
          if (mState.state !== undefined) setIsGlobalMuted(!!mState.state);
          setMuteState(mState);

          setLiveShareReady(true);
        }
      } catch {
        setIsTeams(false);
        setFrameContext("browser");
      }
    };

    init();
  }, []);

  const startConversation = async () => {
    setError("");
    setLoading(true);
    try {
      const res = await fetch("/api/conversation", { method: "POST" });
      const data = await res.json() as any;
      if (!res.ok) throw new Error(data?.error || "Failed to start");

      setRoomUrl(data.conversation_url);
      setConversationId(data.conversation_id);
    } catch (err: any) {
      if (err?.name === "NotAllowedError") {
        setError("Microphone blocked. Enable in System Settings → Privacy → Microphone.");
      } else {
        setError(err?.message || "Something went wrong.");
      }
    } finally {
      setLoading(false);
    }
  };

  const endConversation = async () => {
    if (conversationId) {
      await fetch(`/api/conversation/${conversationId}`, { method: "DELETE" });
    }
    setRoomUrl("");
    setConversationId("");
    setSharedRoomUrl("");
    if (muteState) await muteState.set(false); // Reset mute state
  };

  const shareToEveryone = useCallback(async () => {
    if (!roomUrl) return;
    try {
      if (!meeting || typeof meeting.getAppContentStageSharingCapabilities !== "function") {
        setError("meeting API not supported in this context");
        return;
      }

      const shareCapability: any = await new Promise((resolve, reject) => {
        meeting.getAppContentStageSharingCapabilities((err?: any, capability?: any) => {
          if (err) reject(err);
          else resolve(capability);
        });
      });

      if (!shareCapability.doesAppHaveSharePermission) {
        setError(JSON.stringify(shareCapability));
        return;
      }

      if (roomState) await roomState.set(roomUrl);

      meeting.shareAppContentToStage(
        (err) => {
          if (err) setError(`Share failed: ${JSON.stringify(err)}`);
        },
        `${window.location.origin}/`
      );
    } catch (err: any) {
      setError(`Share error: ${err?.message ?? JSON.stringify(err)}`);
    }
  }, [roomState, roomUrl]);

  // Handle Global Mute Button Click
  const handleToggleAvatarMute = useCallback(() => {
    const newState = !isGlobalMuted;
    if (muteState) {
      muteState.set(newState);
    } else {
      setIsGlobalMuted(newState); // Fallback for local testing
    }
  }, [isGlobalMuted, muteState]);


  // ────────────────────────────────────────────
  // STAGE VIEW
  // ────────────────────────────────────────────
  if (frameContext === FrameContexts.meetingStage) {
    return (
      <div style={{
        position: "fixed", inset: 0, width: "100vw", height: "100vh",
        background: "#000", display: "flex", alignItems: "center", justifyContent: "center",
      }}>
        {sharedRoomUrl ? (
          <div style={{ width: "100%", height: "100%", maxWidth: "calc(100vh * 16 / 9)" }}>
            <TavusCall 
              roomUrl={sharedRoomUrl} 
              isGlobalMuted={isGlobalMuted}
              onToggleAvatarMute={handleToggleAvatarMute}
            />
          </div>
        ) : (
          <div style={{ color: "#aaa", textAlign: "center" }}>
            <p>Waiting for presenter to start...</p>
          </div>
        )}
      </div>
    );
  }

  // ────────────────────────────────────────────
  // SIDE PANEL VIEW
  // ────────────────────────────────────────────
  return (
    <div style={{
      display: "flex", flexDirection: "column", alignItems: "center", gap: "16px",
      padding: "16px", minHeight: "100vh", background: "#111827", color: "#fff",
    }}>
      <h1 style={{ fontSize: "1.25rem", fontWeight: "bold", marginTop: "8px" }}>
        Talk to Charlie
      </h1>

      {error && (
        <div style={{ background: "#7f1d1d", color: "#fca5a5", padding: "12px", borderRadius: "8px", width: "100%" }}>
          ⚠️ {error}
        </div>
      )}

      {!roomUrl ? (
        <button
          onClick={startConversation}
          disabled={loading}
          style={{
            background: loading ? "#374151" : "#2563eb", color: "#fff", padding: "12px",
            borderRadius: "12px", border: "none", cursor: loading ? "not-allowed" : "pointer",
            width: "100%", fontWeight: 600, fontSize: "1rem", transition: "background 0.2s",
          }}
        >
          {loading ? "Starting..." : "▶ Start Conversation"}
        </button>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: "12px", width: "100%" }}>

          {sharedRoomUrl ? (
             <div style={{
               background: "#1f2937", border: "1px solid #374151",
               padding: "24px 16px", borderRadius: "12px", textAlign: "center"
             }}>
               <p style={{ fontSize: "2rem", margin: "0 0 8px 0" }}>📺</p>
               <p style={{ fontSize: "0.95rem", color: "#e5e7eb", margin: 0, fontWeight: "bold" }}>
                 Avatar is live on the Stage.
               </p>
               <p style={{ fontSize: "0.8rem", color: "#9ca3af", marginTop: "8px", lineHeight: "1.4" }}>
                 Manage controls from the main meeting stage view.
               </p>
             </div>
          ) : (
             <div style={{ width: "100%", aspectRatio: "16/9", borderRadius: "12px", overflow: "hidden" }}>
               <TavusCall 
                 roomUrl={roomUrl} 
                 isGlobalMuted={isGlobalMuted}
                 onToggleAvatarMute={handleToggleAvatarMute}
               />
             </div>
          )}

          {isTeams && !sharedRoomUrl && (
            <button
              onClick={shareToEveryone}
              disabled={!liveShareReady}
              style={{
                background: liveShareReady ? "#7c3aed" : "#374151", color: "#fff", padding: "12px",
                borderRadius: "12px", border: "none", cursor: liveShareReady ? "pointer" : "not-allowed",
                width: "100%", fontWeight: 600, fontSize: "1rem",
              }}
            >
              🖥️ Share Avatar to Everyone
            </button>
          )}

          <button
            onClick={endConversation}
            style={{
              background: "#7f1d1d", color: "#fca5a5", padding: "10px", borderRadius: "12px",
              border: "none", cursor: "pointer", width: "100%", fontWeight: 600, fontSize: "0.9rem",
            }}
          >
            ⏹ End Conversation
          </button>
        </div>
      )}
    </div>
  );
}

// ────────────────────────────────────────────
// TAVUS CALL COMPONENT
// ────────────────────────────────────────────

type Props = { 
  roomUrl: string;
  isGlobalMuted: boolean;
  onToggleAvatarMute: () => void;
};

export function TavusCall({ roomUrl, isGlobalMuted, onToggleAvatarMute }: Props) {
  const wrapperRef = useRef<HTMLDivElement>(null);
  const callRef = useRef<any>(null);
  const audioRef = useRef<HTMLAudioElement | null>(null);

  const [status, setStatus] = useState<"connecting" | "connected" | "error">("connecting");
  const [isLocalMicOn, setIsLocalMicOn] = useState(true);

  // 1. SILENT MODE AUR INTERRUPT (Bina video roke)
  useEffect(() => {
    if (audioRef.current) {
      audioRef.current.muted = isGlobalMuted; 
    }

    if (callRef.current) {
      callRef.current.sendAppMessage({ event: "interrupt" }, "*");
      callRef.current.sendAppMessage({ type: "interrupt" }, "*");
    }
  }, [isGlobalMuted]);

  // 2. AAPKA MIC HAMESHA INDEPENDENT RAHEGA
  useEffect(() => {
    if (callRef.current) {
      callRef.current.setLocalAudio(isLocalMicOn);
    }
  }, [isLocalMicOn]);

  useEffect(() => {
    if (!roomUrl || !wrapperRef.current) return;
    let destroyed = false;

    const start = async () => {
      const DailyIframe = (await import("@daily-co/daily-js")).default;
      const existing = DailyIframe.getCallInstance();

      if (existing) await existing.destroy();
      if (destroyed) return;

      const callObject = DailyIframe.createCallObject({
        audioSource: true,
        videoSource: false, 
        subscribeToTracksAutomatically: true,
      });

      callRef.current = callObject;

      callObject.on("track-started", (event: any) => {
        if (!event?.track || event?.participant?.local) return;
        const { track, participant } = event;

        if (track.kind === "audio" && participant.user_name === "TeamsUser") {
          return;
        }

        if (track.kind === "video" && wrapperRef.current) {
          let video = wrapperRef.current.querySelector("video") as HTMLVideoElement | null;
          if (!video) {
            video = document.createElement("video");
            video.autoplay = true;
            video.playsInline = true;
            video.style.cssText = "width:100%;height:100%;object-fit:contain;background:#000;";
            wrapperRef.current.appendChild(video);
          }
          const stream = (video.srcObject as MediaStream) ?? new MediaStream();
          stream.addTrack(track);
          video.srcObject = stream;
          video.play().catch(console.error);
          setStatus("connected");
        }

        if (track.kind === "audio") {
          if (!audioRef.current) {
            const audio = document.createElement("audio");
            audio.id = "tavus-avatar-audio";
            audio.autoplay = true;
            audio.muted = isGlobalMuted; 
            document.body.appendChild(audio);
            audioRef.current = audio;
          }
          const stream = (audioRef.current.srcObject as MediaStream) ?? new MediaStream();
          stream.addTrack(track);
          audioRef.current.srcObject = stream;
          audioRef.current.play().catch(console.error);
        }
      });

      callObject.on("error", () => setStatus("error"));

      await callObject.join({
        url: roomUrl,
        userName: "TeamsUser", 
        startVideoOff: true, 
        startAudioOff: !isLocalMicOn, 
      });

      if (destroyed) await callObject.destroy();
    };

    start().catch(() => setStatus("error"));

    return () => {
      destroyed = true;
      callRef.current?.destroy();
      callRef.current = null;
      if (audioRef.current) {
        audioRef.current.srcObject = null;
        audioRef.current.remove();
        audioRef.current = null;
      }
    };
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [roomUrl]);

  return (
    <div ref={wrapperRef} style={{ position: "relative", width: "100%", height: "100%", background: "#000", borderRadius: "12px", overflow: "hidden", display: "flex", alignItems: "center", justifyContent: "center" }}>
      {status !== "connected" && (
        <div style={{ color: status === "error" ? "#f87171" : "#aaa", textAlign: "center" }}>
          {status === "connecting" ? (
            <p>Connecting to avatar...</p>
          ) : (
            <span>⚠️ Connection failed.</span>
          )}
        </div>
      )}

      {status === "connected" && (
        <div style={{ position: "absolute", bottom: "24px", display: "flex", gap: "12px", zIndex: 10 }}>
          
          <button
            onClick={() => setIsLocalMicOn(!isLocalMicOn)}
            style={{
              background: isLocalMicOn ? "rgba(55, 65, 81, 0.8)" : "#ef4444",
              color: "#fff", border: "1px solid rgba(255, 255, 255, 0.1)", padding: "10px 16px", borderRadius: "8px", cursor: "pointer", fontWeight: 600, fontSize: "0.875rem", backdropFilter: "blur(4px)", transition: "all 0.2s",
            }}
          >
            {isLocalMicOn ? "🎙️ Mic ON" : "🔇 Mic OFF"}
          </button>

          <button
            onClick={onToggleAvatarMute}
            style={{
              background: isGlobalMuted ? "#ef4444" : "rgba(55, 65, 81, 0.8)",
              color: "#fff", border: "1px solid rgba(255, 255, 255, 0.1)", padding: "10px 16px", borderRadius: "8px", cursor: "pointer", fontWeight: 600, fontSize: "0.875rem", backdropFilter: "blur(4px)", transition: "all 0.2s",
            }}
          >
            {isGlobalMuted ? "🔕 Avatar is Silent" : "🔊 Stop Avatar"}
          </button>

        </div>
      )}
    </div>
  );
}