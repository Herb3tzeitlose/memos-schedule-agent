package main

import (
	"context"
	"encoding/json"
	"flag"
	"fmt"
	"log"
	"os"
	"strings"
	"time"

	"github.com/Herb3tzeitlose/memos-schedule-agent/internal/config"
	"github.com/Herb3tzeitlose/memos-schedule-agent/internal/memos"
	"github.com/Herb3tzeitlose/memos-schedule-agent/internal/providers/outlook"
)

func main() {
	log.SetFlags(0)
	if len(os.Args) < 2 {
		printUsage()
		os.Exit(1)
	}

	switch os.Args[1] {
	case "doctor":
		runDoctor(os.Args[2:])
	case "auth":
		runAuth(os.Args[2:])
	case "outlook":
		runOutlook(os.Args[2:])
	case "memos":
		runMemos(os.Args[2:])
	case "help", "-h", "--help":
		printUsage()
	default:
		fmt.Fprintf(os.Stderr, "Unknown subcommand: %s\n\n", os.Args[1])
		printUsage()
		os.Exit(1)
	}
}

func printUsage() {
	fmt.Println(`schedule-agent — Marsh (OpenClaw) 专属纯 CLI 安全底座（无常驻进程）

用法:
  schedule-agent doctor [-config path]
      检测 Outlook 纯日历与 Memos PRIVATE 只读连通性

  schedule-agent auth outlook [-config path]
      微软官方 Device Code Flow 授权（仅纯日历权限，零邮箱权限）

  schedule-agent outlook list [-date YYYY-MM-DD] [-from RFC3339 -to RFC3339]
      查询指定日期或区间内的主日历与「AI 建议日程」副日历（输出 JSON）

  schedule-agent outlook add -title "..." -start "..." -end "..." [-proposed] [-force] [-desc "..."] [-location "..."]
      添加日程：默认自动检测主日历冲突，撞车自动降级写副日历（输出 JSON）

  schedule-agent outlook promote -id "<draft_event_id>"
      将「AI 建议日程」副日历中的草案日程正式转正移入主日历（输出 JSON）

  schedule-agent outlook cleanup [-before YYYY-MM-DD]
      清理指定日期（默认今天 00:00）之前副日历中未确认的过期草案（绝不触碰主日历）

  schedule-agent memos list-private [-limit 20] [-tag "..."]
      严格只读拉取 Memos 26.11.3 的 PRIVATE 备忘录（硬编码过滤，无任何写/删能力）`)
}

func loadCfg(cfgPath string) *config.Config {
	if strings.TrimSpace(cfgPath) == "" {
		cfgPath = config.ResolveDefaultPath()
	}
	cfg, err := config.Load(cfgPath)
	if err != nil {
		log.Fatalf("❌ 加载配置失败: %v", err)
	}
	return cfg
}

func newOutlookClient(cfg *config.Config) *outlook.Client {
	return outlook.NewClient(
		cfg.Outlook.ClientID,
		cfg.Outlook.Tenant,
		cfg.TokenPath("outlook.token.json"),
		cfg.Server.Timezone,
	)
}

func printJSON(v any) {
	enc := json.NewEncoder(os.Stdout)
	enc.SetIndent("", "  ")
	enc.SetEscapeHTML(false)
	if err := enc.Encode(v); err != nil {
		log.Fatalf("❌ 输出 JSON 失败: %v", err)
	}
}

func runAuth(args []string) {
	if len(args) < 1 || strings.ToLower(args[0]) != "outlook" {
		log.Fatal("用法: schedule-agent auth outlook [-config config.yaml]")
	}
	fs := flag.NewFlagSet("auth outlook", flag.ExitOnError)
	cfgPath := fs.String("config", "", "path to config.yaml")
	_ = fs.Parse(args[1:])

	cfg := loadCfg(*cfgPath)
	ctx, cancel := context.WithTimeout(context.Background(), 5*time.Minute)
	defer cancel()

	client := newOutlookClient(cfg)
	if err := client.AuthorizeDeviceCode(ctx); err != nil {
		log.Fatalf("❌ Outlook 授权失败: %v", err)
	}
	profile, err := client.GetProfile(ctx)
	if err != nil {
		log.Fatalf("⚠️ Token 已保存，但读取账号信息失败: %v", err)
	}
	fmt.Printf("\n✅ Outlook 纯日历授权成功！已登录账号: %s <%s>\n", profile.DisplayName, profile.Email())
	fmt.Printf("   Token 已安全保存至: %s\n", cfg.TokenPath("outlook.token.json"))
}

func runDoctor(args []string) {
	fs := flag.NewFlagSet("doctor", flag.ExitOnError)
	cfgPath := fs.String("config", "", "path to config.yaml")
	_ = fs.Parse(args)

	cfg := loadCfg(*cfgPath)
	ctx, cancel := context.WithTimeout(context.Background(), 30*time.Second)
	defer cancel()

	fmt.Println("🩺 schedule-agent 安全底座连通性与红线自检")
	fmt.Println("------------------------------------------------------------")

	// 1. Memos strictly PRIVATE read-only
	fmt.Printf("[1/2] 检测 Memos 只读红线 (%s) ... ", cfg.Memos.BaseURL)
	if cfg.Memos.BaseURL == "" || cfg.Memos.AccessToken == "" {
		fmt.Println("⚠️ 未配置 memos.base_url 或 memos.access_token，跳过")
	} else {
		mc := memos.NewClient(cfg.Memos.BaseURL, cfg.Memos.AccessToken)
		list, err := mc.ListPrivateMemos(ctx, 20, "")
		if err != nil {
			fmt.Printf("❌ 失败: %v\n", err)
		} else {
			fmt.Printf("✅ 正常（只读拉取 %d 条 PRIVATE 备忘录，0 条 PUBLIC 泄露，无写/删接口）\n", len(list))
		}
	}

	// 2. Outlook pure calendar
	fmt.Printf("[2/2] 检测 Outlook 纯日历 (tenant=%s) ... ", cfg.Outlook.Tenant)
	if !cfg.Outlook.Enabled {
		fmt.Println("⏭️ 已关闭")
	} else {
		oc := newOutlookClient(cfg)
		profile, err := oc.GetProfile(ctx)
		if err != nil {
			fmt.Printf("❌ 失败: %v\n", err)
		} else {
			cals, err := oc.ListCalendars(ctx)
			if err != nil {
				fmt.Printf("⚠️ 账号 %s 已连通，但读取日历失败: %v\n", profile.Email(), err)
			} else {
				hasSecondary := false
				for _, cal := range cals {
					if strings.EqualFold(cal.Name, cfg.Outlook.SecondaryCalendarName) {
						hasSecondary = true
					}
				}
				fmt.Printf("✅ 正常（账号 %s，共 %d 个日历，副日历 %q 已存在=%v）\n",
					profile.Email(), len(cals), cfg.Outlook.SecondaryCalendarName, hasSecondary)
			}
		}
	}
	fmt.Println("------------------------------------------------------------")
}

func runOutlook(args []string) {
	if len(args) < 1 {
		log.Fatal("用法: schedule-agent outlook <list|add|promote|cleanup> [flags]")
	}
	action := strings.ToLower(args[0])
	switch action {
	case "list":
		runOutlookList(args[1:])
	case "add":
		runOutlookAdd(args[1:])
	case "promote":
		runOutlookPromote(args[1:])
	case "cleanup":
		runOutlookCleanup(args[1:])
	default:
		log.Fatalf("不支持的 outlook 子命令: %s（支持 list / add / promote / cleanup）", action)
	}
}

func runOutlookList(args []string) {
	fs := flag.NewFlagSet("outlook list", flag.ExitOnError)
	cfgPath := fs.String("config", "", "path to config.yaml")
	dateStr := fs.String("date", "", "date in YYYY-MM-DD (default: today)")
	fromStr := fs.String("from", "", "range start (RFC3339 or YYYY-MM-DDTHH:MM:SS)")
	toStr := fs.String("to", "", "range end (RFC3339 or YYYY-MM-DDTHH:MM:SS)")
	_ = fs.Parse(args)

	cfg := loadCfg(*cfgPath)
	oc := newOutlookClient(cfg)
	loc := oc.Location()

	var from, to time.Time
	var err error
	if *fromStr != "" || *toStr != "" {
		if *fromStr == "" || *toStr == "" {
			log.Fatal("❌ 使用区间查询时必须同时指定 -from 和 -to")
		}
		from, err = parseFlexibleTime(*fromStr, loc)
		if err != nil {
			log.Fatalf("❌ 解析 -from 失败: %v", err)
		}
		to, err = parseFlexibleTime(*toStr, loc)
		if err != nil {
			log.Fatalf("❌ 解析 -to 失败: %v", err)
		}
	} else {
		day := time.Now().In(loc)
		if *dateStr != "" {
			day, err = time.ParseInLocation("2006-01-02", *dateStr, loc)
			if err != nil {
				log.Fatalf("❌ 解析 -date 失败（需 YYYY-MM-DD）: %v", err)
			}
		}
		from = time.Date(day.Year(), day.Month(), day.Day(), 0, 0, 0, 0, loc)
		to = from.Add(24 * time.Hour)
	}

	ctx, cancel := context.WithTimeout(context.Background(), 30*time.Second)
	defer cancel()

	primary, proposed, err := oc.ListEvents(ctx, cfg.Outlook.SecondaryCalendarName, from, to)
	if err != nil {
		log.Fatalf("❌ 查询 Outlook 日历失败: %v", err)
	}

	printJSON(map[string]any{
		"timezone":                cfg.Server.Timezone,
		"from":                    from.Format(time.RFC3339),
		"to":                      to.Format(time.RFC3339),
		"secondary_calendar_name": cfg.Outlook.SecondaryCalendarName,
		"primary_events":          primary,
		"proposed_events":         proposed,
	})
}

func runOutlookAdd(args []string) {
	fs := flag.NewFlagSet("outlook add", flag.ExitOnError)
	cfgPath := fs.String("config", "", "path to config.yaml")
	title := fs.String("title", "", "event title (required)")
	startStr := fs.String("start", "", "start time (e.g. 2026-12-11T14:00:00+08:00 or 2026-12-11 14:00)")
	endStr := fs.String("end", "", "end time (e.g. 2026-12-11T15:30:00+08:00 or 2026-12-11 15:30)")
	desc := fs.String("desc", "", "event description")
	location := fs.String("location", "", "event location")
	proposed := fs.Bool("proposed", false, "write directly to secondary AI proposed calendar")
	force := fs.Bool("force", false, "force write to primary calendar even if conflicts exist")
	_ = fs.Parse(args)

	if strings.TrimSpace(*title) == "" || strings.TrimSpace(*startStr) == "" || strings.TrimSpace(*endStr) == "" {
		log.Fatal("❌ 必须指定 -title、-start 和 -end")
	}

	cfg := loadCfg(*cfgPath)
	oc := newOutlookClient(cfg)
	loc := oc.Location()

	startTime, err := parseFlexibleTime(*startStr, loc)
	if err != nil {
		log.Fatalf("❌ 解析 -start 失败: %v", err)
	}
	endTime, err := parseFlexibleTime(*endStr, loc)
	if err != nil {
		log.Fatalf("❌ 解析 -end 失败: %v", err)
	}

	ctx, cancel := context.WithTimeout(context.Background(), 30*time.Second)
	defer cancel()

	res, err := oc.AddEvent(ctx, cfg.Outlook.SecondaryCalendarName, outlook.Event{
		Title:       strings.TrimSpace(*title),
		Description: strings.TrimSpace(*desc),
		Location:    strings.TrimSpace(*location),
		Start:       startTime,
		End:         endTime,
	}, *proposed, *force)
	if err != nil {
		log.Fatalf("❌ 创建 Outlook 日程失败: %v", err)
	}
	printJSON(res)
}

func runOutlookPromote(args []string) {
	fs := flag.NewFlagSet("outlook promote", flag.ExitOnError)
	cfgPath := fs.String("config", "", "path to config.yaml")
	id := fs.String("id", "", "draft event ID in secondary calendar (required)")
	_ = fs.Parse(args)

	if strings.TrimSpace(*id) == "" {
		log.Fatal("❌ 必须指定副日历草案的 -id")
	}

	cfg := loadCfg(*cfgPath)
	oc := newOutlookClient(cfg)
	ctx, cancel := context.WithTimeout(context.Background(), 30*time.Second)
	defer cancel()

	res, err := oc.PromoteEvent(ctx, cfg.Outlook.SecondaryCalendarName, strings.TrimSpace(*id))
	if err != nil {
		log.Fatalf("❌ 转正日程失败: %v", err)
	}
	printJSON(res)
}

func runOutlookCleanup(args []string) {
	fs := flag.NewFlagSet("outlook cleanup", flag.ExitOnError)
	cfgPath := fs.String("config", "", "path to config.yaml")
	beforeStr := fs.String("before", "", "delete unconfirmed drafts ending before YYYY-MM-DD 00:00 (default: today)")
	_ = fs.Parse(args)

	cfg := loadCfg(*cfgPath)
	oc := newOutlookClient(cfg)
	loc := oc.Location()

	now := time.Now().In(loc)
	beforeTime := time.Date(now.Year(), now.Month(), now.Day(), 0, 0, 0, 0, loc)
	if strings.TrimSpace(*beforeStr) != "" {
		parsed, err := time.ParseInLocation("2006-01-02", strings.TrimSpace(*beforeStr), loc)
		if err != nil {
			log.Fatalf("❌ 解析 -before 失败（需 YYYY-MM-DD）: %v", err)
		}
		beforeTime = time.Date(parsed.Year(), parsed.Month(), parsed.Day(), 0, 0, 0, 0, loc)
	}

	ctx, cancel := context.WithTimeout(context.Background(), 30*time.Second)
	defer cancel()

	res, err := oc.CleanupProposed(ctx, cfg.Outlook.SecondaryCalendarName, beforeTime)
	if err != nil {
		log.Fatalf("❌ 清理过期草案失败: %v", err)
	}
	printJSON(res)
}

func runMemos(args []string) {
	if len(args) < 1 || strings.ToLower(args[0]) != "list-private" {
		log.Fatal("用法: schedule-agent memos list-private [-limit 20] [-tag \"...\"] [-config path]")
	}
	fs := flag.NewFlagSet("memos list-private", flag.ExitOnError)
	cfgPath := fs.String("config", "", "path to config.yaml")
	limit := fs.Int("limit", 20, "max number of PRIVATE memos to fetch")
	tag := fs.String("tag", "", "optional tag filter (without #)")
	_ = fs.Parse(args[1:])

	cfg := loadCfg(*cfgPath)
	mc := memos.NewClient(cfg.Memos.BaseURL, cfg.Memos.AccessToken)
	ctx, cancel := context.WithTimeout(context.Background(), 20*time.Second)
	defer cancel()

	list, err := mc.ListPrivateMemos(ctx, *limit, *tag)
	if err != nil {
		log.Fatalf("❌ 拉取 Memos 私密备忘录失败: %v", err)
	}

	printJSON(map[string]any{
		"visibility_enforced": "PRIVATE",
		"read_only":           true,
		"count":               len(list),
		"memos":               list,
	})
}

func parseFlexibleTime(raw string, loc *time.Location) (time.Time, error) {
	s := strings.TrimSpace(raw)
	layouts := []string{
		time.RFC3339,
		"2006-01-02T15:04:05",
		"2006-01-02 15:04:05",
		"2006-01-02T15:04",
		"2006-01-02 15:04",
	}
	for _, layout := range layouts {
		if layout == time.RFC3339 {
			if t, err := time.Parse(layout, s); err == nil {
				return t.In(loc), nil
			}
			continue
		}
		if t, err := time.ParseInLocation(layout, s, loc); err == nil {
			return t, nil
		}
	}
	return time.Time{}, fmt.Errorf("unsupported time format %q (use YYYY-MM-DDTHH:MM:SS+08:00 or 'YYYY-MM-DD HH:MM')", raw)
}
