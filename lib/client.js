/**
 * dsh-jobhunt — 桌面端设置面板（client.js）
 *
 * 宿主契约：
 *  - window.__ModuleLoader__.load({ id, factory })，exports.apply / inject；inject: ["slots"]
 *  - ctx.slots.inject("settings.section", ...) 挂到「设置」里的一个独立分区
 *  - 数据全走 /api/plugins/dsh-jobhunt/*
 */
window.__ModuleLoader__.load({
	id: "dsh-jobhunt",
	factory: (require) => {
		var module = { exports: {} };
		var exports = module.exports;
		Object.defineProperty(exports, Symbol.toStringTag, { value: "Module" });
		const react = require("react");

		const inject = ["slots"];
		const PLUGIN_ID = "dsh-jobhunt";
		const API = "/api/plugins/dsh-jobhunt";
		const h = react.createElement;
		const cx = (...names) => names.filter(Boolean).join(" ");

		async function api(method, path, body) {
			try {
				const response = await fetch(API + path, {
					method,
					headers: { "content-type": "application/json" },
					...(body !== undefined ? { body: JSON.stringify(body) } : {}),
				});
				const data = await response.json().catch(() => null);
				if (data) return data;
				return { ok: false, error: `HTTP ${response.status}` };
			} catch (error) {
				return { ok: false, error: String(error instanceof Error ? error.message : error) };
			}
		}

		let cssPromise = null;
		function useCss() {
			const [css, setCss] = react.useState(null);
			react.useEffect(() => {
				let alive = true;
				cssPromise ??= fetch(`${API}/ui/panel.css`).then((r) => (r.ok ? r.text() : "")).catch(() => "");
				cssPromise.then((text) => { if (alive) setCss(text); if (text === "") cssPromise = null; });
				return () => { alive = false; };
			}, []);
			return css;
		}

		function Switch({ checked, onChange, label, disabled }) {
			return h("button", { type: "button", role: "switch", "aria-checked": checked === true, "aria-label": label, disabled, className: "jh-switch", onClick: () => onChange(!checked) },
				h("span", { className: "jh-switch-thumb" }));
		}
		const Button = ({ variant, children, ...props }) => h("button", { type: "button", ...props, className: cx("jh-btn", variant) }, children);
		const Input = (props) => h("input", { spellCheck: false, autoComplete: "off", ...props, className: cx("jh-input", props.className) });
		const Num = (props) => h("input", { type: "number", inputMode: "numeric", ...props, className: "jh-input num" });
		const Dot = (state) => state === "ongoing"
			? h("svg", { className: "jh-spin", width: 14, height: 14, viewBox: "0 0 24 24", "aria-hidden": true },
				h("circle", { cx: 12, cy: 12, r: 9.5 }))
			: h("span", { className: "jh-dot", "data-state": state, "aria-hidden": true });
		const State = (state, text, title) => h("span", { className: "jh-state", "data-state": state, title: title ?? text, role: "status" }, Dot(state), h("span", null, text));
		const Tag = (text, tone) => h("span", { className: "jh-tag", "data-tone": tone }, text);
		function Row({ title, desc, stack, children }) {
			return h("div", { className: cx("jh-row", stack && "stack") },
				h("div", { className: "jh-row-title" }, h("span", null, title), desc ? h("span", { className: "jh-row-desc" }, desc) : null),
				h("div", { className: "jh-ctl" }, children));
		}
		function Group({ title, children }) {
			return h("section", { className: "jh-group" }, title ? h("h3", { className: "jh-group-head" }, h("span", null, title)) : null, children);
		}

		const fmtTime = (ms) => {
			if (typeof ms !== "number" || !Number.isFinite(ms)) return "--";
			const d = new Date(ms);
			const p = (n) => String(n).padStart(2, "0");
			return `${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
		};
		const joinMajors = (arr) => (Array.isArray(arr) ? arr.join(", ") : "");
		const splitMajors = (s) => String(s || "").split(/[,，、\s]+/).map((x) => x.trim()).filter(Boolean);

		// 城市范围预设（与 sources.json 的 city 字段一致）
		const CITY_PRESETS = [
			{ label: "广东全省", cities: ["广东"] },
			{ label: "广州", cities: ["广州"] },
			{ label: "佛山", cities: ["佛山"] },
			{ label: "东莞", cities: ["东莞"] },
			{ label: "珠海", cities: ["珠海"] },
			{ label: "湛江", cities: ["湛江"] },
			{ label: "肇庆", cities: ["肇庆"] },
			{ label: "惠州", cities: ["惠州"] },
			{ label: "广西全省", cities: ["广西"] },
			{ label: "南宁", cities: ["南宁"] },
			{ label: "柳州", cities: ["柳州"] },
			{ label: "桂林", cities: ["桂林"] },
			{ label: "梧州", cities: ["梧州"] },
			{ label: "玉林", cities: ["玉林"] },
			{ label: "北海", cities: ["北海"] },
			{ label: "钦州", cities: ["钦州"] },
			{ label: "湖南全省", cities: ["湖南"] },
			{ label: "长沙", cities: ["长沙"] },
			{ label: "株洲", cities: ["株洲"] },
			{ label: "岳阳", cities: ["岳阳"] },
			{ label: "邵阳", cities: ["邵阳"] },
			{ label: "国考(全国)", cities: ["全国"] },
		];

		function JobhuntSection() {
			const css = useCss();
			const [cfg, setCfg] = react.useState(null);
			const [status, setStatus] = react.useState(null);
			const [busy, setBusy] = react.useState(false);
			const [toast, setToast] = react.useState(null);
			const [lastResult, setLastResult] = react.useState(null);
			const [resumeMsg, setResumeMsg] = react.useState("");

			const notify = (text) => { setToast({ text, key: Date.now() }); setTimeout(() => setToast(null), 2600); };

			const loadState = async () => {
				const r = await api("GET", "/state");
				if (r.ok) { setCfg(r.config || {}); setStatus(r.status || null); }
			};
			react.useEffect(() => { loadState(); }, []);

			const patch = async (p) => {
				const r = await api("POST", "/config", p);
				if (r.ok) { setCfg(r.config || {}); notify("已保存"); } else notify(r.error || "保存失败");
			};

			const saveProfile = async (profile) => {
				const r = await api("POST", "/profile", profile);
				if (r.ok) { setCfg(r.config || {}); notify("画像已保存"); } else notify(r.error || "保存失败");
			};

			const runNow = async () => {
				setBusy(true);
				const r = await api("POST", "/run", {});
				setBusy(false);
				if (r.ok) {
					setLastResult(r.result);
					const c = r.result?.counts || {};
					notify(`完成：研究生 ${c.graduate ?? '-'} / 本科 ${c.undergrad ?? '-'}`);
					loadState();
				} else notify(r.error || "抓取失败");
			};

			const onResumeFile = async (e) => {
				const file = e.target.files && e.target.files[0];
				if (!file) return;
				setBusy(true);
				setResumeMsg("解析中…");
				const buf = await file.arrayBuffer();
				let binary = "";
				const bytes = new Uint8Array(buf);
				for (let i = 0; i < bytes.length; i++) binary += String.fromCharCode(bytes[i]);
				const base64 = btoa(binary);
				const r = await api("POST", "/upload-resume", { base64, filename: file.name });
				setBusy(false);
				if (r.ok && r.draft) {
					const d = r.draft;
					if (d.ok === false) { setResumeMsg(d.note || "解析失败"); return; }
					setResumeMsg(`识别：${d.degree || "?"} · 专业 ${joinMajors(d.majors) || "?"}。已填入下方，请确认后保存。`);
					if (d.majors && d.majors.length) {
						setCfg((c) => ({ ...c, profile: { ...(c.profile || {}), graduate: { ...(c.profile?.graduate || {}), major_include: d.majors } } }));
					}
					if (d.undergrad_majors && d.undergrad_majors.length) {
						setCfg((c) => ({ ...c, profile: { ...(c.profile || {}), undergrad: { ...(c.profile?.undergrad || {}), major_include: d.undergrad_majors } } }));
					}
				} else {
					setResumeMsg((r.draft && r.draft.note) || r.error || "上传失败");
				}
			};

			if (css === null) return null;
			if (cfg === null) {
				return h("div", { className: "jh" },
					css === "" ? null : h("style", { "data-plugin-css": `${PLUGIN_ID}/panel.css` }, css),
					h("p", { className: "jh-muted" }, "加载中…"));
			}

			const prof = cfg.profile || {};
			const grad = prof.graduate || {};
			const under = prof.undergrad || {};
			const outputs = (status && status.outputs) || [];
			const lastRun = status && status.lastRun;

			return h("div", { className: "jh" },
				css === "" ? null : h("style", { "data-plugin-css": `${PLUGIN_ID}/panel.css` }, css),
				toast ? h("div", { className: "jh-toast", key: toast.key }, toast.text) : null,

				h(Group, { title: "立即抓取" },
					h(Row, { title: "抓一次岗位", desc: lastResult ? `结果：研究生 ${lastResult.counts?.graduate ?? '-'} / 本科 ${lastResult.counts?.undergrad ?? '-'}` : (lastRun ? `上次：${fmtTime(lastRun.at)}` : "还没跑过") },
						h(Button, { variant: "primary", disabled: busy, onClick: runNow }, busy ? "抓取中…" : "立即抓取")),
					lastResult && lastResult.outputPath ? h("p", { className: "jh-muted" }, `已生成：${lastResult.outputPath}`) : null),

				h(Group, { title: "定时抓取" },
					h(Row, { title: "启用每日抓取", desc: cfg.scheduleEnabled === false ? "关着" : `每天 ${cfg.scheduleTime || "08:00"} 自动抓` },
						h(Switch, { checked: cfg.scheduleEnabled !== false, label: "启用每日抓取", onChange: (v) => patch({ scheduleEnabled: v }) })),
					h(Row, { title: "抓取时间", desc: "24 小时制 HH:MM" },
						h(Input, { type: "time", value: cfg.scheduleTime || "08:00", disabled: cfg.scheduleEnabled === false,
							onChange: (e) => setCfg({ ...cfg, scheduleTime: e.target.value }),
							onBlur: (e) => patch({ scheduleTime: String(e.target.value || "08:00") }) })),
					h(Row, { title: "每次最多公告数", desc: "1~200" },
						h(Num, { value: cfg.maxAnnouncements ?? 40, min: 1, max: 200,
							onChange: (e) => setCfg({ ...cfg, maxAnnouncements: Number(e.target.value) }),
							onBlur: (e) => patch({ maxAnnouncements: Number(e.target.value) }) }))),

				h(Group, { title: "范围筛选" },
					h(Row, { title: "学历范围", desc: "只保留勾选的身份；都不勾=研究生+本科都要", stack: true },
						h("div", { className: "jh-chips" }, ["研究生", "本科"].map((id) =>
							h("button", {
								key: id, type: "button",
								className: cx("jh-chip", (Array.isArray(cfg.degrees) ? cfg.degrees : []).includes(id) && "on"),
								onClick: () => {
									const cur = Array.isArray(cfg.degrees) ? cfg.degrees.slice() : [];
									const i = cur.indexOf(id);
									if (i >= 0) cur.splice(i, 1); else cur.push(id);
									patch({ degrees: cur });
								},
							}, id)))),
					h(Row, { title: "城市范围", desc: "勾选要抓的城市；都不勾=全部（含国考）", stack: true },
						h("div", { className: "jh-chips" }, CITY_PRESETS.map((p) => {
							const cur = Array.isArray(cfg.cities) ? cfg.cities : [];
							const on = p.cities.every((c) => cur.includes(c));
							return h("button", {
								key: p.label, type: "button",
								className: cx("jh-chip", on && "on"),
								onClick: () => {
									let next = Array.isArray(cfg.cities) ? cfg.cities.slice() : [];
									if (on) next = next.filter((c) => !p.cities.includes(c));
									else p.cities.forEach((c) => { if (!next.includes(c)) next.push(c); });
									patch({ cities: next });
								},
							}, p.label);
						}))),
					h(Row, { title: "公告发布范围", desc: "只抓这段时间内发布的公告；留空=不限。例：最近30天就填一个近30天前的起始日", stack: true },
						h("div", { className: "jh-daterange" },
							h("span", { className: "jh-muted" }, "从"),
							h(Input, { type: "date", value: cfg.dateFrom || "",
								onChange: (e) => setCfg({ ...cfg, dateFrom: e.target.value }),
								onBlur: (e) => patch({ dateFrom: String(e.target.value || "") }) }),
							h("span", { className: "jh-muted" }, "到"),
							h(Input, { type: "date", value: cfg.dateTo || "",
								onChange: (e) => setCfg({ ...cfg, dateTo: e.target.value }),
								onBlur: (e) => patch({ dateTo: String(e.target.value || "") }) }),
							h(Button, { variant: "ghost", disabled: busy,
								onClick: () => {
									const d = new Date(Date.now() - 30 * 864e5);
									const s = d.toISOString().slice(0, 10);
									setCfg({ ...cfg, dateFrom: s });
									patch({ dateFrom: s });
								} }, "近30天"),
							h(Button, { variant: "ghost", disabled: busy,
								onClick: () => {
									setCfg({ ...cfg, dateFrom: "", dateTo: "" });
									patch({ dateFrom: "", dateTo: "" });
								} }, "清除")))),

				h(Group, { title: "报岗画像（双身份）" },
					h(Row, { title: "研究生身份 · 专业", desc: "「包含」匹配；默认：人工智能 / A084010", stack: true },
						h(Input, { value: joinMajors(grad.major_include), placeholder: "人工智能, A084010",
							onChange: (e) => setCfg({ ...cfg, profile: { ...prof, graduate: { ...grad, major_include: splitMajors(e.target.value) } } }),
							onBlur: (e) => saveProfile({ ...prof, graduate: { ...grad, major_include: splitMajors(e.target.value) } }) })),
					h(Row, { title: "本科身份 · 专业", desc: "默认：计算机科学与技术 / A0812", stack: true },
						h(Input, { value: joinMajors(under.major_include), placeholder: "计算机科学与技术, A0812",
							onChange: (e) => setCfg({ ...cfg, profile: { ...prof, undergrad: { ...under, major_include: splitMajors(e.target.value) } } }),
							onBlur: (e) => saveProfile({ ...prof, undergrad: { ...under, major_include: splitMajors(e.target.value) } }) })),
					h(Row, { title: "排除仅应届岗位", desc: "只保留「不限」报考对象的岗位" },
						h(Switch, { checked: (prof.exclude?.exclude_fresh_graduate) !== false, label: "排除应届",
							onChange: (v) => { const ex = { ...(prof.exclude || {}), exclude_fresh_graduate: v }; setCfg({ ...cfg, profile: { ...prof, exclude: ex } }); saveProfile({ ...prof, exclude: ex }); } })),
					h(Row, { title: "排除限党员岗位", desc: "只保留政治面貌「不限」的岗位" },
						h(Switch, { checked: (prof.exclude?.exclude_party_required) !== false, label: "排除党员",
							onChange: (v) => { const ex = { ...(prof.exclude || {}), exclude_party_required: v }; setCfg({ ...cfg, profile: { ...prof, exclude: ex } }); saveProfile({ ...prof, exclude: ex }); } })),
					h(Row, { title: "扩大专业范围", desc: "把电子信息 / 软件 / 智能等相近专业也纳入（岗位会更多）" },
						h(Switch, { checked: cfg.expandMajors === true, label: "扩大范围", onChange: (v) => patch({ expandMajors: v }) }))),

				h(Group, { title: "上传简历（自动识别专业）" },
					h(Row, { title: "选择简历文件", desc: resumeMsg || "支持 .docx / .txt（PDF 需系统有解析库）；识别后可在上面确认" , stack: true },
						h("input", { type: "file", accept: ".docx,.pdf,.txt", disabled: busy, onChange: onResumeFile, className: "jh-file" }))),

				h(Group, { title: "已生成的 Excel" },
					outputs.length === 0
						? h("p", { className: "jh-muted" }, "还没有生成过。点上面「立即抓取」跑一次。")
						: h("ul", { className: "jh-list" }, outputs.map((o) => h("li", { key: o.name, className: "jh-item" },
							h("a", { className: "jh-link", href: `${API}/download?name=${encodeURIComponent(o.name)}` }, o.name),
							h("span", { className: "jh-muted" }, ` ${(o.size / 1024).toFixed(0)} KB · ${fmtTime(o.mtime)}`))))));
		}

		exports.inject = inject;
		exports.apply = (ctx) => {
			ctx.effect(() => ctx.slots.inject("settings.section", () => ctx.slots.register({
				name: "settings.section",
				id: "dsh-jobhunt",
				order: 60,
				label: () => "考公岗位采集",
			}, JobhuntSection)), `${PLUGIN_ID}: panel`);
		};
		return module.exports;
	},
});
