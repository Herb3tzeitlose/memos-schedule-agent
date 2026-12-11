package config

import (
	"fmt"
	"os"
	"path/filepath"
	"time"

	"gopkg.in/yaml.v3"
)

type Config struct {
	Server  ServerConfig  `yaml:"server"`
	Memos   MemosConfig   `yaml:"memos"`
	Outlook OutlookConfig `yaml:"outlook"`

	// BaseDir is the directory containing the loaded config.yaml so relative data_dir works from any CWD.
	BaseDir string `yaml:"-"`
}

type ServerConfig struct {
	Timezone string `yaml:"timezone"`
	DataDir  string `yaml:"data_dir"`
}

type MemosConfig struct {
	BaseURL     string `yaml:"base_url"`
	AccessToken string `yaml:"access_token"`
}

type OutlookConfig struct {
	Enabled               bool   `yaml:"enabled"`
	ClientID              string `yaml:"client_id"`
	Tenant                string `yaml:"tenant"`
	SecondaryCalendarName string `yaml:"secondary_calendar_name"`
}

// ResolveDefaultPath locates config.yaml via SCHEDULE_AGENT_CONFIG, CWD, or next to the binary.
func ResolveDefaultPath() string {
	if envPath := os.Getenv("SCHEDULE_AGENT_CONFIG"); envPath != "" {
		return envPath
	}
	if _, err := os.Stat("config.yaml"); err == nil {
		return "config.yaml"
	}
	if exe, err := os.Executable(); err == nil {
		candidate := filepath.Join(filepath.Dir(exe), "config.yaml")
		if _, err := os.Stat(candidate); err == nil {
			return candidate
		}
	}
	return "config.yaml"
}

// Load reads YAML config (ignoring any legacy unused sections), expands ${ENV_VAR}, and validates.
func Load(path string) (*Config, error) {
	absPath, err := filepath.Abs(path)
	if err != nil {
		return nil, fmt.Errorf("resolve config path %q: %w", path, err)
	}
	raw, err := os.ReadFile(absPath)
	if err != nil {
		return nil, fmt.Errorf("read config %q: %w", absPath, err)
	}

	expanded := os.ExpandEnv(string(raw))
	var cfg Config
	if err := yaml.Unmarshal([]byte(expanded), &cfg); err != nil {
		return nil, fmt.Errorf("parse yaml %q: %w", absPath, err)
	}

	cfg.BaseDir = filepath.Dir(absPath)
	applyDefaults(&cfg)
	if err := validate(&cfg); err != nil {
		return nil, err
	}
	return &cfg, nil
}

func applyDefaults(cfg *Config) {
	if cfg.Server.Timezone == "" {
		cfg.Server.Timezone = "Asia/Shanghai"
	}
	if cfg.Server.DataDir == "" {
		cfg.Server.DataDir = "./data"
	}
	if cfg.Outlook.Tenant == "" {
		cfg.Outlook.Tenant = "consumers"
	}
	if cfg.Outlook.SecondaryCalendarName == "" {
		cfg.Outlook.SecondaryCalendarName = "AI 建议日程"
	}
}

func validate(cfg *Config) error {
	if _, err := time.LoadLocation(cfg.Server.Timezone); err != nil {
		return fmt.Errorf("invalid timezone %q: %w", cfg.Server.Timezone, err)
	}
	return nil
}

// TokenPath resolves token storage relative to config.yaml's directory when data_dir is relative.
func (c *Config) TokenPath(filename string) string {
	dir := c.Server.DataDir
	if !filepath.IsAbs(dir) && c.BaseDir != "" {
		dir = filepath.Join(c.BaseDir, dir)
	}
	return filepath.Join(dir, filename)
}
