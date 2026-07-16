from dataclasses import dataclass


@dataclass
class AppConfig:
    app_name: str = "ระบบช่วยจัดตารางเวรและวางแผน OT — Preset Shift"
    normal_paid_hours_per_day: float = 8.0
    monthly_regular_hour_limit: float = 176.0
    max_consecutive_days: int = 6
    min_rest_hours: float = 8.0
    default_hourly_wage: float = 100.0
    solver_time_limit_seconds: int = 90
    solver_mip_gap: float = 0.02
    max_site_staff_warning: int = 25


CONFIG = AppConfig()
