package outlook

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"os"
	"path/filepath"
	"sort"
	"strings"
	"sync"
	"time"
)

const (
	graphBaseURL = "https://graph.microsoft.com/v1.0"
	// Strict pure-calendar minimum privilege scopes (ZERO mail scopes!).
	calendarOnlyScopes = "Calendars.ReadWrite offline_access User.Read"
)

type TokenData struct {
	AccessToken  string    `json:"access_token"`
	RefreshToken string    `json:"refresh_token"`
	ExpiresAt    time.Time `json:"expires_at"`
	Scope        string    `json:"scope"`
}

type UserProfile struct {
	DisplayName       string `json:"displayName"`
	Mail              string `json:"mail"`
	UserPrincipalName string `json:"userPrincipalName"`
}

func (u UserProfile) Email() string {
	if strings.TrimSpace(u.Mail) != "" {
		return strings.TrimSpace(u.Mail)
	}
	return strings.TrimSpace(u.UserPrincipalName)
}

type Calendar struct {
	ID        string `json:"id"`
	Name      string `json:"name"`
	IsDefault bool   `json:"isDefaultCalendar"`
}

type Event struct {
	ID          string    `json:"id,omitempty"`
	Calendar    string    `json:"calendar"` // "primary" | "proposed"
	Title       string    `json:"title"`
	Description string    `json:"description,omitempty"`
	Location    string    `json:"location,omitempty"`
	Start       time.Time `json:"start"`
	End         time.Time `json:"end"`
	IsAllDay    bool      `json:"is_all_day,omitempty"`
}

type AddResult struct {
	Status    string  `json:"status"` // "created_primary" | "created_proposed" | "downgraded_due_to_conflict"
	Event     Event   `json:"event"`
	Conflicts []Event `json:"conflicts,omitempty"`
}

type PromoteResult struct {
	Status        string `json:"status"`
	PrimaryEvent  Event  `json:"primary_event"`
	RemovedDraftID string `json:"removed_draft_id"`
}

type CleanupResult struct {
	Status       string   `json:"status"`
	Before       string   `json:"before"`
	DeletedCount int      `json:"deleted_count"`
	DeletedTitles []string `json:"deleted_titles,omitempty"`
}

type Client struct {
	clientID   string
	tenant     string
	tokenPath  string
	timezone   string
	httpClient *http.Client

	mu    sync.Mutex
	token *TokenData
}

func NewClient(clientID, tenant, tokenPath, timezone string) *Client {
	if strings.TrimSpace(tenant) == "" {
		tenant = "consumers"
	}
	if strings.TrimSpace(timezone) == "" {
		timezone = "Asia/Shanghai"
	}
	return &Client{
		clientID:   strings.TrimSpace(clientID),
		tenant:     strings.TrimSpace(tenant),
		tokenPath:  tokenPath,
		timezone:   timezone,
		httpClient: &http.Client{Timeout: 20 * time.Second},
	}
}

func (c *Client) Location() *time.Location {
	loc, err := time.LoadLocation(c.timezone)
	if err != nil {
		return time.Local
	}
	return loc
}

// AuthorizeDeviceCode runs Microsoft's OAuth2 Device Code Flow with pure-calendar scopes only.
func (c *Client) AuthorizeDeviceCode(ctx context.Context) error {
	if c.clientID == "" {
		return errors.New("outlook.client_id is required in config.yaml")
	}

	deviceURL := fmt.Sprintf("https://login.microsoftonline.com/%s/oauth2/v2.0/devicecode", c.tenant)
	form := url.Values{}
	form.Set("client_id", c.clientID)
	form.Set("scope", calendarOnlyScopes)

	req, err := http.NewRequestWithContext(ctx, http.MethodPost, deviceURL, strings.NewReader(form.Encode()))
	if err != nil {
		return err
	}
	req.Header.Set("Content-Type", "application/x-www-form-urlencoded")

	resp, err := c.httpClient.Do(req)
	if err != nil {
		return err
	}
	defer resp.Body.Close()
	body, _ := io.ReadAll(resp.Body)
	if resp.StatusCode < 200 || resp.StatusCode >= 300 {
		return fmt.Errorf("request device code failed (%d): %s", resp.StatusCode, strings.TrimSpace(string(body)))
	}

	var dc struct {
		DeviceCode      string `json:"device_code"`
		UserCode        string `json:"user_code"`
		VerificationURI string `json:"verification_uri"`
		ExpiresIn       int    `json:"expires_in"`
		Interval        int    `json:"interval"`
	}
	if err := json.Unmarshal(body, &dc); err != nil {
		return fmt.Errorf("decode device code response: %w", err)
	}

	fmt.Println("\n============================================================")
	fmt.Println("Outlook 个人账号纯日历授权（微软官方 Device Code Flow · 零邮箱权限）")
	fmt.Printf("1. 请在浏览器打开: %s\n", dc.VerificationURI)
	fmt.Printf("2. 输入授权码:     %s\n", dc.UserCode)
	fmt.Printf("3. 登录你的 Outlook 账号并同意权限 (%s)\n", calendarOnlyScopes)
	fmt.Println("============================================================")
	fmt.Println("等待浏览器完成授权...")

	interval := time.Duration(dc.Interval) * time.Second
	if interval < 3*time.Second {
		interval = 5 * time.Second
	}
	deadline := time.Now().Add(time.Duration(dc.ExpiresIn) * time.Second)
	tokenURL := fmt.Sprintf("https://login.microsoftonline.com/%s/oauth2/v2.0/token", c.tenant)

	for time.Now().Before(deadline) {
		select {
		case <-ctx.Done():
			return ctx.Err()
		case <-time.After(interval):
		}

		pollForm := url.Values{}
		pollForm.Set("grant_type", "urn:ietf:params:oauth:grant-type:device_code")
		pollForm.Set("client_id", c.clientID)
		pollForm.Set("device_code", dc.DeviceCode)

		tReq, _ := http.NewRequestWithContext(ctx, http.MethodPost, tokenURL, strings.NewReader(pollForm.Encode()))
		tReq.Header.Set("Content-Type", "application/x-www-form-urlencoded")
		tResp, err := c.httpClient.Do(tReq)
		if err != nil {
			return err
		}
		tBody, _ := io.ReadAll(tResp.Body)
		tResp.Body.Close()

		if tResp.StatusCode == http.StatusOK {
			tok, err := parseTokenResponse(tBody)
			if err != nil {
				return err
			}
			return c.saveToken(tok)
		}

		var errResp struct {
			Error            string `json:"error"`
			ErrorDescription string `json:"error_description"`
		}
		_ = json.Unmarshal(tBody, &errResp)
		switch errResp.Error {
		case "authorization_pending":
			continue
		case "slow_down":
			interval += 5 * time.Second
			continue
		default:
			return fmt.Errorf("outlook auth failed (%s): %s", errResp.Error, errResp.ErrorDescription)
		}
	}
	return errors.New("device code expired before authorization completed")
}

func (c *Client) ensureAccessToken(ctx context.Context) (string, error) {
	c.mu.Lock()
	defer c.mu.Unlock()

	if c.token == nil {
		tok, err := c.loadTokenLocked()
		if err != nil {
			return "", fmt.Errorf("outlook not authorized yet (run `schedule-agent auth outlook`): %w", err)
		}
		c.token = tok
	}

	if time.Now().Add(2*time.Minute).Before(c.token.ExpiresAt) && c.token.AccessToken != "" {
		return c.token.AccessToken, nil
	}
	if c.token.RefreshToken == "" {
		return "", errors.New("outlook token expired and has no refresh_token; re-run `schedule-agent auth outlook`")
	}

	tokenURL := fmt.Sprintf("https://login.microsoftonline.com/%s/oauth2/v2.0/token", c.tenant)
	form := url.Values{}
	form.Set("client_id", c.clientID)
	form.Set("grant_type", "refresh_token")
	form.Set("refresh_token", c.token.RefreshToken)
	form.Set("scope", calendarOnlyScopes)

	req, err := http.NewRequestWithContext(ctx, http.MethodPost, tokenURL, strings.NewReader(form.Encode()))
	if err != nil {
		return "", err
	}
	req.Header.Set("Content-Type", "application/x-www-form-urlencoded")

	resp, err := c.httpClient.Do(req)
	if err != nil {
		return "", err
	}
	defer resp.Body.Close()
	body, _ := io.ReadAll(resp.Body)
	if resp.StatusCode != http.StatusOK {
		return "", fmt.Errorf("refresh outlook token failed (%d): %s", resp.StatusCode, strings.TrimSpace(string(body)))
	}

	tok, err := parseTokenResponse(body)
	if err != nil {
		return "", err
	}
	if tok.RefreshToken == "" {
		tok.RefreshToken = c.token.RefreshToken
	}
	if err := c.saveTokenLocked(tok); err != nil {
		return "", err
	}
	c.token = tok
	return tok.AccessToken, nil
}

func parseTokenResponse(body []byte) (*TokenData, error) {
	var raw struct {
		AccessToken  string `json:"access_token"`
		RefreshToken string `json:"refresh_token"`
		ExpiresIn    int    `json:"expires_in"`
		Scope        string `json:"scope"`
	}
	if err := json.Unmarshal(body, &raw); err != nil {
		return nil, err
	}
	if raw.AccessToken == "" {
		return nil, errors.New("empty access_token in response")
	}
	return &TokenData{
		AccessToken:  raw.AccessToken,
		RefreshToken: raw.RefreshToken,
		ExpiresAt:    time.Now().Add(time.Duration(raw.ExpiresIn) * time.Second),
		Scope:        raw.Scope,
	}, nil
}

func (c *Client) loadTokenLocked() (*TokenData, error) {
	raw, err := os.ReadFile(c.tokenPath)
	if err != nil {
		return nil, err
	}
	var tok TokenData
	if err := json.Unmarshal(raw, &tok); err != nil {
		return nil, err
	}
	return &tok, nil
}

func (c *Client) saveToken(tok *TokenData) error {
	c.mu.Lock()
	defer c.mu.Unlock()
	c.token = tok
	return c.saveTokenLocked(tok)
}

func (c *Client) saveTokenLocked(tok *TokenData) error {
	if err := os.MkdirAll(filepath.Dir(c.tokenPath), 0o700); err != nil {
		return err
	}
	raw, err := json.MarshalIndent(tok, "", "  ")
	if err != nil {
		return err
	}
	return os.WriteFile(c.tokenPath, raw, 0o600)
}

func (c *Client) graphDo(ctx context.Context, method, path string, payload any) ([]byte, error) {
	accessToken, err := c.ensureAccessToken(ctx)
	if err != nil {
		return nil, err
	}

	var bodyReader io.Reader
	if payload != nil {
		raw, err := json.Marshal(payload)
		if err != nil {
			return nil, err
		}
		bodyReader = bytes.NewReader(raw)
	}

	req, err := http.NewRequestWithContext(ctx, method, graphBaseURL+path, bodyReader)
	if err != nil {
		return nil, err
	}
	req.Header.Set("Authorization", "Bearer "+accessToken)
	req.Header.Set("Prefer", fmt.Sprintf(`outlook.timezone="%s"`, c.timezone))
	if payload != nil {
		req.Header.Set("Content-Type", "application/json")
	}

	resp, err := c.httpClient.Do(req)
	if err != nil {
		return nil, err
	}
	defer resp.Body.Close()

	body, _ := io.ReadAll(resp.Body)
	if resp.StatusCode < 200 || resp.StatusCode >= 300 {
		return nil, fmt.Errorf("graph %s %s failed (%d): %s", method, path, resp.StatusCode, strings.TrimSpace(string(body)))
	}
	return body, nil
}

func (c *Client) GetProfile(ctx context.Context) (UserProfile, error) {
	body, err := c.graphDo(ctx, http.MethodGet, "/me", nil)
	if err != nil {
		return UserProfile{}, err
	}
	var p UserProfile
	if err := json.Unmarshal(body, &p); err != nil {
		return UserProfile{}, err
	}
	return p, nil
}

func (c *Client) ListCalendars(ctx context.Context) ([]Calendar, error) {
	body, err := c.graphDo(ctx, http.MethodGet, "/me/calendars", nil)
	if err != nil {
		return nil, err
	}
	var resp struct {
		Value []Calendar `json:"value"`
	}
	if err := json.Unmarshal(body, &resp); err != nil {
		return nil, err
	}
	return resp.Value, nil
}

func (c *Client) findSecondaryCalendarID(ctx context.Context, name string) (string, error) {
	cals, err := c.ListCalendars(ctx)
	if err != nil {
		return "", err
	}
	for _, cal := range cals {
		if strings.EqualFold(strings.TrimSpace(cal.Name), strings.TrimSpace(name)) {
			return cal.ID, nil
		}
	}
	return "", nil
}

func (c *Client) EnsureSecondaryCalendar(ctx context.Context, name string) (string, error) {
	id, err := c.findSecondaryCalendarID(ctx, name)
	if err != nil {
		return "", err
	}
	if id != "" {
		return id, nil
	}
	body, err := c.graphDo(ctx, http.MethodPost, "/me/calendars", map[string]any{
		"name":  name,
		"color": "lightBlue",
	})
	if err != nil {
		return "", err
	}
	var created Calendar
	if err := json.Unmarshal(body, &created); err != nil {
		return "", err
	}
	return created.ID, nil
}

func (c *Client) listCalendarEvents(ctx context.Context, calendarID, label string, from, to time.Time) ([]Event, error) {
	base := "/me/calendarView"
	if calendarID != "" {
		base = fmt.Sprintf("/me/calendars/%s/calendarView", url.PathEscape(calendarID))
	}
	q := url.Values{}
	q.Set("startDateTime", from.UTC().Format(time.RFC3339))
	q.Set("endDateTime", to.UTC().Format(time.RFC3339))
	q.Set("$top", "100")

	body, err := c.graphDo(ctx, http.MethodGet, base+"?"+q.Encode(), nil)
	if err != nil {
		return nil, err
	}

	var resp struct {
		Value []struct {
			ID       string `json:"id"`
			Subject  string `json:"subject"`
			IsAllDay bool   `json:"isAllDay"`
			Body     struct {
				Content string `json:"content"`
			} `json:"body"`
			Location struct {
				DisplayName string `json:"displayName"`
			} `json:"location"`
			Start struct {
				DateTime string `json:"dateTime"`
			} `json:"start"`
			End struct {
				DateTime string `json:"dateTime"`
			} `json:"end"`
		} `json:"value"`
	}
	if err := json.Unmarshal(body, &resp); err != nil {
		return nil, err
	}

	loc := c.Location()
	out := make([]Event, 0, len(resp.Value))
	for _, item := range resp.Value {
		st, _ := parseGraphTime(item.Start.DateTime, loc)
		et, _ := parseGraphTime(item.End.DateTime, loc)
		out = append(out, Event{
			ID:          item.ID,
			Calendar:    label,
			Title:       item.Subject,
			Description: strings.TrimSpace(item.Body.Content),
			Location:    strings.TrimSpace(item.Location.DisplayName),
			Start:       st,
			End:         et,
			IsAllDay:    item.IsAllDay,
		})
	}
	sort.Slice(out, func(i, j int) bool { return out[i].Start.Before(out[j].Start) })
	return out, nil
}

// ListEvents returns both primary and secondary ("AI 建议日程") calendar events in [from, to].
func (c *Client) ListEvents(ctx context.Context, secondaryName string, from, to time.Time) ([]Event, []Event, error) {
	primary, err := c.listCalendarEvents(ctx, "", "primary", from, to)
	if err != nil {
		return nil, nil, err
	}
	secID, err := c.findSecondaryCalendarID(ctx, secondaryName)
	if err != nil {
		return primary, nil, err
	}
	if secID == "" {
		return primary, []Event{}, nil
	}
	proposed, err := c.listCalendarEvents(ctx, secID, "proposed", from, to)
	if err != nil {
		return primary, nil, err
	}
	return primary, proposed, nil
}

// AddEvent enforces deterministic primary-calendar conflict checking and auto-downgrades to secondary calendar on collision.
func (c *Client) AddEvent(ctx context.Context, secondaryName string, ev Event, forceProposed, forcePrimary bool) (AddResult, error) {
	if strings.TrimSpace(ev.Title) == "" {
		return AddResult{}, errors.New("event title is required")
	}
	if !ev.End.After(ev.Start) {
		return AddResult{}, errors.New("event end time must be after start time")
	}

	if forceProposed {
		secID, err := c.EnsureSecondaryCalendar(ctx, secondaryName)
		if err != nil {
			return AddResult{}, err
		}
		created, err := c.createRawEvent(ctx, secID, "proposed", ev)
		if err != nil {
			return AddResult{}, err
		}
		return AddResult{Status: "created_proposed", Event: created}, nil
	}

	// Check primary calendar for timed conflicts
	existing, err := c.listCalendarEvents(ctx, "", "primary", ev.Start.Add(-1*time.Minute), ev.End.Add(1*time.Minute))
	if err != nil {
		return AddResult{}, fmt.Errorf("check primary calendar conflicts: %w", err)
	}
	var conflicts []Event
	for _, ex := range existing {
		if ex.IsAllDay {
			continue
		}
		if ex.Start.Before(ev.End) && ex.End.After(ev.Start) {
			conflicts = append(conflicts, ex)
		}
	}

	if len(conflicts) > 0 && !forcePrimary {
		secID, err := c.EnsureSecondaryCalendar(ctx, secondaryName)
		if err != nil {
			return AddResult{}, err
		}
		created, err := c.createRawEvent(ctx, secID, "proposed", ev)
		if err != nil {
			return AddResult{}, err
		}
		return AddResult{
			Status:    "downgraded_due_to_conflict",
			Event:     created,
			Conflicts: conflicts,
		}, nil
	}

	created, err := c.createRawEvent(ctx, "", "primary", ev)
	if err != nil {
		return AddResult{}, err
	}
	return AddResult{
		Status:    "created_primary",
		Event:     created,
		Conflicts: conflicts,
	}, nil
}

// PromoteEvent moves a confirmed draft event from the secondary calendar into the primary calendar safely.
func (c *Client) PromoteEvent(ctx context.Context, secondaryName, draftEventID string) (PromoteResult, error) {
	if strings.TrimSpace(draftEventID) == "" {
		return PromoteResult{}, errors.New("draft event id is required")
	}
	secID, err := c.findSecondaryCalendarID(ctx, secondaryName)
	if err != nil {
		return PromoteResult{}, err
	}
	if secID == "" {
		return PromoteResult{}, fmt.Errorf("secondary calendar %q not found", secondaryName)
	}

	getPath := fmt.Sprintf("/me/calendars/%s/events/%s", url.PathEscape(secID), url.PathEscape(draftEventID))
	body, err := c.graphDo(ctx, http.MethodGet, getPath, nil)
	if err != nil {
		return PromoteResult{}, fmt.Errorf("fetch draft event: %w", err)
	}

	var raw struct {
		Subject  string `json:"subject"`
		IsAllDay bool   `json:"isAllDay"`
		Body     struct {
			Content string `json:"content"`
		} `json:"body"`
		Location struct {
			DisplayName string `json:"displayName"`
		} `json:"location"`
		Start struct {
			DateTime string `json:"dateTime"`
		} `json:"start"`
		End struct {
			DateTime string `json:"dateTime"`
		} `json:"end"`
	}
	if err := json.Unmarshal(body, &raw); err != nil {
		return PromoteResult{}, err
	}

	loc := c.Location()
	st, err := parseGraphTime(raw.Start.DateTime, loc)
	if err != nil {
		return PromoteResult{}, err
	}
	et, err := parseGraphTime(raw.End.DateTime, loc)
	if err != nil {
		return PromoteResult{}, err
	}

	// Step 1: create in primary calendar first so data is never lost
	primaryEv, err := c.createRawEvent(ctx, "", "primary", Event{
		Title:       raw.Subject,
		Description: strings.TrimSpace(raw.Body.Content),
		Location:    strings.TrimSpace(raw.Location.DisplayName),
		Start:       st,
		End:         et,
		IsAllDay:    raw.IsAllDay,
	})
	if err != nil {
		return PromoteResult{}, fmt.Errorf("create promoted primary event: %w", err)
	}

	// Step 2: remove the old draft from secondary calendar
	if err := c.deleteRawEvent(ctx, secID, draftEventID); err != nil {
		return PromoteResult{
			Status:         "promoted_but_draft_delete_failed",
			PrimaryEvent:   primaryEv,
			RemovedDraftID: draftEventID,
		}, fmt.Errorf("created primary event %s, but deleting draft failed: %w", primaryEv.ID, err)
	}

	return PromoteResult{
		Status:         "promoted",
		PrimaryEvent:   primaryEv,
		RemovedDraftID: draftEventID,
	}, nil
}

// CleanupProposed deletes expired unconfirmed draft events in the secondary calendar before `beforeTime`.
// It NEVER touches the primary calendar.
func (c *Client) CleanupProposed(ctx context.Context, secondaryName string, beforeTime time.Time) (CleanupResult, error) {
	secID, err := c.findSecondaryCalendarID(ctx, secondaryName)
	if err != nil {
		return CleanupResult{}, err
	}
	if secID == "" {
		return CleanupResult{
			Status: "ok",
			Before: beforeTime.Format(time.RFC3339),
		}, nil
	}

	from := beforeTime.AddDate(0, 0, -30)
	drafts, err := c.listCalendarEvents(ctx, secID, "proposed", from, beforeTime)
	if err != nil {
		return CleanupResult{}, err
	}

	var deletedTitles []string
	for _, ev := range drafts {
		// Strictly delete only events that ended on or before beforeTime
		if ev.End.After(beforeTime) {
			continue
		}
		if err := c.deleteRawEvent(ctx, secID, ev.ID); err != nil {
			return CleanupResult{
				Status:        "partial_error",
				Before:        beforeTime.Format(time.RFC3339),
				DeletedCount:  len(deletedTitles),
				DeletedTitles: deletedTitles,
			}, err
		}
		deletedTitles = append(deletedTitles, ev.Title)
	}

	return CleanupResult{
		Status:        "ok",
		Before:        beforeTime.Format(time.RFC3339),
		DeletedCount:  len(deletedTitles),
		DeletedTitles: deletedTitles,
	}, nil
}

func (c *Client) createRawEvent(ctx context.Context, calendarID, label string, ev Event) (Event, error) {
	path := "/me/events"
	if calendarID != "" {
		path = fmt.Sprintf("/me/calendars/%s/events", url.PathEscape(calendarID))
	}
	payload := map[string]any{
		"subject": ev.Title,
		"body": map[string]string{
			"contentType": "Text",
			"content":     ev.Description,
		},
		"start": map[string]string{
			"dateTime": ev.Start.In(c.Location()).Format("2006-01-02T15:04:05"),
			"timeZone": c.timezone,
		},
		"end": map[string]string{
			"dateTime": ev.End.In(c.Location()).Format("2006-01-02T15:04:05"),
			"timeZone": c.timezone,
		},
		"isAllDay": ev.IsAllDay,
	}
	if ev.Location != "" {
		payload["location"] = map[string]string{"displayName": ev.Location}
	}

	body, err := c.graphDo(ctx, http.MethodPost, path, payload)
	if err != nil {
		return Event{}, err
	}
	var created struct {
		ID string `json:"id"`
	}
	if err := json.Unmarshal(body, &created); err != nil {
		return Event{}, err
	}
	ev.ID = created.ID
	ev.Calendar = label
	return ev, nil
}

func (c *Client) deleteRawEvent(ctx context.Context, calendarID, eventID string) error {
	path := fmt.Sprintf("/me/calendars/%s/events/%s", url.PathEscape(calendarID), url.PathEscape(eventID))
	_, err := c.graphDo(ctx, http.MethodDelete, path, nil)
	return err
}

func parseGraphTime(raw string, loc *time.Location) (time.Time, error) {
	layouts := []string{
		time.RFC3339,
		"2006-01-02T15:04:05.0000000",
		"2006-01-02T15:04:05",
	}
	for _, layout := range layouts {
		if t, err := time.ParseInLocation(layout, raw, loc); err == nil {
			return t, nil
		}
	}
	return time.Time{}, fmt.Errorf("unrecognized graph time %q", raw)
}
