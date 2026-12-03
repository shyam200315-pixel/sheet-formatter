import { Controller, Post, Get, Delete, Body, Param, UseInterceptors, Sse, MessageEvent } from '@nestjs/common';
import { CacheInterceptor } from '@nestjs/cache-manager';
import { SyncService } from './sync.service.js';
import { Observable } from 'rxjs';
import { map } from 'rxjs/operators';

@Controller('api/sync')
export class SyncController {
  constructor(private readonly syncService: SyncService) {}

  @Post('upload')
  async uploadData(@Body() body: { data: any[], isAppend?: boolean }) {
    if (!body || !body.data) {
      throw new Error("Invalid payload: 'data' property is required.");
    }
    return this.syncService.saveData('historicalData', body.data, body.isAppend);
  }

  @Get('download')
  async downloadData() {
    return this.syncService.getData('historicalData');
  }

  @Get('metadata')
  async getMetadata() {
    return this.syncService.getMetadata('historicalData');
  }

  @Delete('clear')
  async clearData() {
    return this.syncService.clearData('historicalData');
  }

  @Delete('file/:fileId')
  async deleteFile(@Param('fileId') fileId: string) {
    return this.syncService.deleteFile('historicalData', decodeURIComponent(fileId));
  }

  @Delete('date/:date')
  async deleteByDate(@Param('date') date: string) {
    return this.syncService.deleteByDate('historicalData', date);
  }

  @Get('targets')
  async getTargets() {
    return this.syncService.getTargets();
  }

  @Post('targets')
  async saveTargets(@Body() body: { targets: any }) {
    if (!body || !body.targets) {
      throw new Error("Invalid payload: 'targets' property is required.");
    }
    return this.syncService.saveTargets(body.targets);
  }

  // Dead Stock Table 2 Endpoints
  @Post('deadstock/upload')
  async uploadDeadStockData(@Body() body: { data: any[], isAppend?: boolean }) {
    if (!body || !body.data) {
      throw new Error("Invalid payload: 'data' property is required.");
    }
    return this.syncService.saveDeadStockData(body.data, body.isAppend);
  }

  @Get('deadstock/download')
  async downloadDeadStockData() {
    return this.syncService.getDeadStockData();
  }

  @Get('deadstock/metadata')
  async getDeadStockMetadata() {
    return this.syncService.getDeadStockMetadata();
  }

  @Delete('deadstock/clear')
  async clearDeadStockData() {
    return this.syncService.clearDeadStockData();
  }

  @Delete('deadstock/file/:fileId')
  async deleteDeadStockFile(@Param('fileId') fileId: string) {
    return this.syncService.deleteDeadStockFile(decodeURIComponent(fileId));
  }

  @Delete('deadstock/date/:date')
  async deleteDeadStockByDate(@Param('date') date: string) {
    return this.syncService.deleteDeadStockByDate(date);
  }

  // Loyalty & Customer Audit Endpoints
  @Post('loyalty/upload')
  async uploadLoyaltyData(@Body() body: { data: any[], isAppend?: boolean }) {
    if (!body || !body.data) {
      throw new Error("Invalid payload: 'data' property is required.");
    }
    return this.syncService.saveLoyaltyData(body.data, body.isAppend);
  }

  @Get('loyalty/download')
  async downloadLoyaltyData() {
    return this.syncService.getLoyaltyData();
  }

  @Get('loyalty/metadata')
  async getLoyaltyMetadata() {
    return this.syncService.getLoyaltyMetadata();
  }

  @Delete('loyalty/clear')
  async clearLoyaltyData() {
    return this.syncService.clearLoyaltyData();
  }

  @Delete('loyalty/file/:fileId')
  async deleteLoyaltyFile(@Param('fileId') fileId: string) {
    return this.syncService.deleteLoyaltyFile(decodeURIComponent(fileId));
  }

  @Delete('loyalty/date/:date')
  async deleteLoyaltyByDate(@Param('date') date: string) {
    return this.syncService.deleteLoyaltyByDate(date);
  }

  // Stock Analyzer Endpoints (Latest Snapshot)
  @Post('stock/upload')
  async uploadStockData(@Body() body: { data: any[], fileName?: string, isAppend?: boolean }) {
    if (!body || !body.data) {
      throw new Error("Invalid payload: 'data' property is required.");
    }
    return this.syncService.saveStockData(body.data, body.fileName, body.isAppend);
  }

  @Get('stock/download')
  async downloadStockData() {
    return this.syncService.getStockData();
  }

  @Get('stock/metadata')
  async getStockMetadata() {
    return this.syncService.getStockMetadata();
  }

  @Delete('stock/clear')
  async clearStockData() {
    return this.syncService.clearStockData();
  }

  // Biometric Device Approval Endpoints
  @Post('biometric/request')
  async requestBiometricAccess(@Body() body: { deviceId: string; deviceName: string }) {
    if (!body || !body.deviceId || !body.deviceName) {
      throw new Error("Invalid payload: 'deviceId' and 'deviceName' are required.");
    }
    return this.syncService.requestBiometricDevice(body.deviceId, body.deviceName);
  }

  @Get('biometric/status/:deviceId')
  async getBiometricStatus(@Param('deviceId') deviceId: string) {
    return this.syncService.getBiometricDeviceStatus(decodeURIComponent(deviceId));
  }

  @Get('biometric/devices')
  async getBiometricDevices() {
    return this.syncService.getBiometricDevices();
  }

  @Post('biometric/approve/:deviceId')
  async approveBiometricDevice(@Param('deviceId') deviceId: string) {
    return this.syncService.updateBiometricDeviceStatus(decodeURIComponent(deviceId), 'approved');
  }

  @Post('biometric/reject/:deviceId')
  async rejectBiometricDevice(@Param('deviceId') deviceId: string) {
    return this.syncService.updateBiometricDeviceStatus(decodeURIComponent(deviceId), 'rejected');
  }

  @Delete('biometric/:deviceId')
  async deleteBiometricDevice(@Param('deviceId') deviceId: string) {
    return this.syncService.deleteBiometricDevice(decodeURIComponent(deviceId));
  }

  
  @Get('storage')
  async getStorageStats() {
    return this.syncService.getStorageStats();
  }

  @Sse('updates')
  streamUpdates(): Observable<MessageEvent> {
    return this.syncService.updates$.asObservable().pipe(
      map((payload) => ({ data: payload || { type: 'update' } } as MessageEvent))
    );
  }
}
