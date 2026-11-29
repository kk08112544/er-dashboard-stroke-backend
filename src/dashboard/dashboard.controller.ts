import { Controller, Get, Param, Query, UsePipes, ValidationPipe } from '@nestjs/common';
import { DashboardService } from './dashboard.service.js';
import { SearchDto } from './dto/search-dashboard.dto.js';

/** ชนิดข้อมูลที่ service คืนค่า (แก้ TS4053 โดยไม่ต้อง export interface ใน service) */
type Res<K extends keyof DashboardService> = DashboardService[K] extends (...a: any[]) => Promise<infer R> ? R : never;

@Controller('dashboard')
@UsePipes(new ValidationPipe({ transform: true }))
export class DashboardController {
  constructor(private readonly dashboardService: DashboardService) {}

  /** ปีงบประมาณที่มีในชีต (ใช้ทำ dropdown) */
  @Get('fiscalYears')
  findFiscalYears(): Promise<Res<'findFiscalYears'>> {
    return this.dashboardService.findFiscalYears();
  }

  /** การ์ดภาพรวม: รวมทุกปีงบ ไม่มีเงื่อนไขปี/เดือน */
  @Get('overview')
  findOverview(): Promise<Res<'findOverview'>> {
    return this.dashboardService.findOverview();
  }

  /** KPI cards: ค่าตัวชี้วัดรวมตามปีงบ/เดือน */
  @Get('summary')
  findSummary(@Query() dto: SearchDto): Promise<Res<'findSummary'>> {
    return this.dashboardService.findSummary(dto);
  }

  /** ค่าตัวชี้วัดรายเดือน (กราฟ) */
  @Get('MonthlyIndicator')
  findMonthlyIndicator(@Query() dto: SearchDto): Promise<Res<'findMonthlyIndicator'>> {
    return this.dashboardService.findMonthlyIndicator(dto);
  }

  /** จำนวนรายรายเดือนของทุกแถว (ตาราง) */
  @Get('MonthlyCount')
  findMonthlyCount(@Query() dto: SearchDto): Promise<Res<'findMonthlyCount'>> {
    return this.dashboardService.findMonthlyCount(dto);
  }

  /** ตัวชี้วัดรายตัว เช่น /stroke-dashboard/indicator/1?financialYear=2569 */
  @Get('indicator/:code')
  findIndicator(@Param('code') code: string, @Query() dto: SearchDto): Promise<Res<'findIndicator'>> {
    return this.dashboardService.findIndicator(code, dto);
  }
}