import { Entity, Column, PrimaryGeneratedColumn, Index, CreateDateColumn, UpdateDateColumn } from 'typeorm';

@Entity('biometric_device')
export class BiometricDevice {
  @PrimaryGeneratedColumn('uuid')
  id: string;

  @Column({ type: 'varchar', unique: true })
  @Index()
  deviceId: string;

  @Column({ type: 'varchar' })
  deviceName: string;

  @Column({ type: 'varchar', default: 'pending' })
  status: string; // 'pending' | 'approved' | 'rejected'

  @CreateDateColumn()
  createdAt: Date;

  @UpdateDateColumn()
  updatedAt: Date;
}
