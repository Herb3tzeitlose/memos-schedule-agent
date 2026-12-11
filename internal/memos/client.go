package memos

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"regexp"
	"strconv"
	"strings"
	"time"
)

// Memo represents a read-only PRIVATE memo returned by Memos 26.11.3 (/api/memos).
// This package intentionally contains NO write, update, or delete methods.
type Memo struct {
	Name        string   `json:"name,omitempty"`
	UID         string   `json:"uid,omitempty"`
	State       string   `json:"state,omitempty"`
	Visibility  string   `json:"visibility,omitempty"`
	Content     string   `json:"content,omitempty"`
	CreateTime  string   `json:"createTime,omitempty"`
	DisplayTime string   `json:"displayTime,omitempty"`
	UpdateTime  string   `json:"updateTime,omitempty"`
	Tags        []string `json:"tags,omitempty"`
}

type listMemosResponse struct {
	Memos         []Memo `json:"memos"`
	NextPageToken string `json:"nextPageToken"`
}

var inlineTagRe = regexp.MustCompile(`(?:^|\s)#([^\s#.,!?;:，。！？；：()（）\[\]【】]+)`)

type Client struct {
	baseURL     string
	accessToken string
	httpClient  *http.Client
}

func NewClient(baseURL, accessToken string) *Client {
	return &Client{
		baseURL:     strings.TrimRight(strings.TrimSpace(baseURL), "/"),
		accessToken: strings.TrimSpace(accessToken),
		httpClient:  &http.Client{Timeout: 15 * time.Second},
	}
}

// IsStrictlyPrivate enforces the non-negotiable PRIVATE-only red line.
func IsStrictlyPrivate(m Memo) bool {
	return strings.EqualFold(strings.TrimSpace(m.Visibility), "PRIVATE")
}

// ExtractTags merges Memos native tags with inline #tag syntax from memo content.
func ExtractTags(m Memo) []string {
	seen := make(map[string]struct{})
	var out []string
	add := func(raw string) {
		clean := strings.TrimPrefix(strings.TrimSpace(raw), "#")
		if clean == "" {
			return
		}
		key := strings.ToLower(clean)
		if _, ok := seen[key]; !ok {
			seen[key] = struct{}{}
			out = append(out, clean)
		}
	}
	for _, t := range m.Tags {
		add(t)
	}
	for _, match := range inlineTagRe.FindAllStringSubmatch(m.Content, -1) {
		if len(match) > 1 {
			add(match[1])
		}
	}
	return out
}

// ListPrivateMemos performs a strictly read-only GET query locked to visibility == "PRIVATE".
func (c *Client) ListPrivateMemos(ctx context.Context, limit int, tagFilter string) ([]Memo, error) {
	if c.baseURL == "" {
		return nil, errors.New("memos.base_url is empty")
	}
	if c.accessToken == "" {
		return nil, errors.New("memos.access_token is empty")
	}
	if limit <= 0 || limit > 200 {
		limit = 20
	}

	fetchSize := limit
	if strings.TrimSpace(tagFilter) != "" && fetchSize < 100 {
		fetchSize = 100
	}

	params := url.Values{}
	params.Set("pageSize", strconv.Itoa(fetchSize))
	params.Set("filter", `visibility == "PRIVATE"`)

	endpoint := fmt.Sprintf("%s/api/memos?%s", c.baseURL, params.Encode())
	req, err := http.NewRequestWithContext(ctx, http.MethodGet, endpoint, nil)
	if err != nil {
		return nil, err
	}
	req.Header.Set("Authorization", "Bearer "+c.accessToken)

	resp, err := c.httpClient.Do(req)
	if err != nil {
		return nil, err
	}
	defer resp.Body.Close()

	body, _ := io.ReadAll(resp.Body)
	if resp.StatusCode < 200 || resp.StatusCode >= 300 {
		return nil, fmt.Errorf("memos GET /api/memos failed (%d): %s", resp.StatusCode, strings.TrimSpace(string(body)))
	}

	var parsed listMemosResponse
	if err := json.Unmarshal(body, &parsed); err != nil {
		return nil, fmt.Errorf("decode memos list: %w", err)
	}

	wantTag := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(tagFilter), "#"))
	privateOnly := make([]Memo, 0, len(parsed.Memos))
	for _, item := range parsed.Memos {
		// Double-defense red line: strictly filter PRIVATE & non-archived only
		if !IsStrictlyPrivate(item) {
			continue
		}
		if strings.EqualFold(strings.TrimSpace(item.State), "ARCHIVED") {
			continue
		}
		item.Tags = ExtractTags(item)
		if wantTag != "" {
			matched := false
			for _, t := range item.Tags {
				if strings.ToLower(t) == wantTag {
					matched = true
					break
				}
			}
			if !matched {
				continue
			}
		}
		privateOnly = append(privateOnly, item)
		if len(privateOnly) >= limit {
			break
		}
	}
	return privateOnly, nil
}
