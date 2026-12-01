import {
  BadRequestException,
  ForbiddenException,
  HttpException,
  Injectable,
  NotFoundException,
  ServiceUnavailableException,
  UnauthorizedException,
} from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { ClientSecretCredential } from '@azure/identity';
import { Client } from '@microsoft/microsoft-graph-client';
import { SendMailRequestDto } from './DTO/graphMail';
import { metrics, SpanStatusCode, trace } from '@opentelemetry/api';

const tracer = trace.getTracer('mail-api.mail-service');
const meter = metrics.getMeter('mail-api.mail-service');
const mailsSentCounter = meter.createCounter('mail.sent', {
  description: 'Correos procesados a traves de Microsoft Graph',
});
interface GraphMessage {
  id?: string;
  internetMessageId?: string;
  conversationId?: string;
  webLink?: string;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  subject?: string;
}

interface GraphUser {
  id?: string;
  mail?: string;
  userPrincipalName?: string;
}

interface GraphErrorLike {
  statusCode?: number | string;
  status?: number | string;
  code?: string;
  message?: string;
  body?: { error?: { code?: string; message?: string } };
}

const mailSendDuration = meter.createHistogram('mail.send.duration', {
  description: 'Duracion del envio de correos via Microsoft Graph',
  unit: 'ms',
});

@Injectable()
export class MailService {
  constructor(private config: ConfigService) {}

  async sendMail(request: SendMailRequestDto) {
    return tracer.startActiveSpan('mail.send', async (span) => {
      const start = performance.now();
      const sender = request.senderMail?.trim().toLowerCase() || 'unknown';
      span.setAttribute('mail.sender', sender);

      try {
        const result = await this.doSendMail(request);
        mailsSentCounter.add(1, { 'mail.sender': sender, outcome: 'success' });
        if (result?.graph.id) {
          span.setAttribute('mail.graph.id', String(result.graph.id));
        }
        return result;
      } catch (error: unknown) {
        const err = error instanceof Error ? error : new Error(String(error));
        mailsSentCounter.add(1, {
          'mail.sender': sender,
          outcome: 'error',
          'error.type': err.constructor.name,
        });
        span.recordException(err);
        span.setStatus({ code: SpanStatusCode.ERROR, message: err.message });
        throw error;
      } finally {
        mailSendDuration.record(performance.now() - start, {
          'mail.sender': sender,
        });
        span.end();
      }
    });
  }

  private async doSendMail({ senderMail, ...mailData }: SendMailRequestDto) {
    if (!mailData) {
      throw new BadRequestException(
        'No se proporciono informacion de correo valida',
      );
    }

    if (!senderMail) {
      throw new BadRequestException(
        'No se proporciono el correo del remitente',
      );
    }

    const normalizedSender = senderMail.trim().toLowerCase();
    const graphClient = await this.createGraphClient();
    const isAllowed = normalizedSender
      ? this.isAllowedMail(normalizedSender)
      : true;

    if (!isAllowed) {
      throw new ForbiddenException('El correo del remitente no esta permitido');
    }

    try {
      const draftMessage = (await graphClient
        .api(`/users/${normalizedSender}/messages`)
        .post(mailData.message)) as GraphMessage;

      await graphClient
        .api(`/users/${normalizedSender}/messages/${draftMessage.id}/send`)
        .post({});

      return {
        ok: true,
        message: 'Correo enviado correctamente',
        graph: {
          id: draftMessage.id,
          internetMessageId: draftMessage.internetMessageId ?? null,
          conversationId: draftMessage.conversationId ?? null,
          webLink: draftMessage.webLink ?? null,
          createdDateTime: draftMessage.createdDateTime ?? null,
          lastModifiedDateTime: draftMessage.lastModifiedDateTime ?? null,
          subject: draftMessage.subject ?? mailData.message.subject,
        },
      };
    } catch (error: unknown) {
      this.handleGraphError(
        error,
        `No fue posible enviar el correo usando el buzon ${normalizedSender}`,
      );
    }
  }

  isAllowedMail(mail: string): boolean {
    const allowedMails = this.config
      .getOrThrow<string>('ALLOWED_MAILS')
      .split(',')
      .map((m) => m.trim().toLowerCase());

    return allowedMails.includes(mail.trim().toLowerCase());
  }

  async testConnection() {
    const mailbox = this.config
      .getOrThrow<string>('MAIL_FROM')
      .trim()
      .toLowerCase();

    try {
      const graphClient = await this.createGraphClient();
      const mailboxInfo = (await graphClient
        .api(`/users/${mailbox}?$select=id,mail,userPrincipalName`)
        .get()) as GraphUser;

      return {
        ok: true,
        message:
          'Autenticacion y acceso al buzon verificados correctamente en Microsoft Graph',
        mailbox,
        mailboxInfo: {
          id: mailboxInfo.id ?? null,
          mail: mailboxInfo.mail ?? null,
          userPrincipalName: mailboxInfo.userPrincipalName ?? null,
        },
      };
    } catch (error: unknown) {
      this.handleGraphError(
        error,
        `No fue posible validar el acceso al buzon ${mailbox}`,
      );
    }
  }

  private async createGraphClient() {
    const credential = new ClientSecretCredential(
      this.config.getOrThrow<string>('TENANT_ID'),
      this.config.getOrThrow<string>('CLIENT_ID'),
      this.config.getOrThrow<string>('CLIENT_SECRET'),
    );

    const token = await credential.getToken(
      'https://graph.microsoft.com/.default',
    );

    if (!token?.token) {
      throw new ServiceUnavailableException(
        'No fue posible obtener un token de acceso para Microsoft Graph',
      );
    }

    return Client.init({
      authProvider: (done) => {
        done(null, token.token);
      },
    });
  }

  private handleGraphError(error: unknown, fallbackMessage: string): never {
    const err: GraphErrorLike =
      typeof error === 'object' && error !== null ? error : {};
    const statusCode = Number(err.statusCode ?? err.status ?? 500);
    const graphCode: string | null = err.body?.error?.code ?? err.code ?? null;
    const graphMessage: string | null =
      err.body?.error?.message ?? err.message ?? null;

    const normalizedMessage = graphMessage?.toLowerCase() ?? '';

    if (
      statusCode === 403 ||
      graphCode === 'ErrorAccessDenied' ||
      graphCode === 'Authorization_RequestDenied' ||
      normalizedMessage.includes('access denied') ||
      normalizedMessage.includes('insufficient privileges')
    ) {
      throw new ForbiddenException({
        message: fallbackMessage,
        detail:
          'Microsoft Graph rechazo la operacion por permisos insuficientes. Verifica los permisos de la aplicacion y el admin consent.',
        graph: {
          code: graphCode,
          message: graphMessage,
        },
      });
    }

    if (statusCode === 404 || graphCode === 'ResourceNotFound') {
      throw new NotFoundException({
        message: fallbackMessage,
        detail: 'El recurso indicado no existe o no es accesible.',
        graph: {
          code: graphCode,
          message: graphMessage,
        },
      });
    }

    if (statusCode === 401 || graphCode === 'InvalidAuthenticationToken') {
      throw new UnauthorizedException({
        message: fallbackMessage,
        detail:
          'Microsoft Graph rechazo el token de acceso. Revisa las credenciales y la autenticacion.',
        graph: {
          code: graphCode,
          message: graphMessage,
        },
      });
    }

    if (statusCode === 429) {
      throw new HttpException(
        {
          message: fallbackMessage,
          detail: 'Microsoft Graph ha limitado temporalmente las solicitudes.',
          graph: {
            code: graphCode,
            message: graphMessage,
          },
        },
        429,
      );
    }

    if (statusCode >= 500) {
      throw new ServiceUnavailableException({
        message: fallbackMessage,
        detail:
          'Microsoft Graph presenta un error temporal o no está disponible.',
        graph: {
          code: graphCode,
          message: graphMessage,
        },
      });
    }

    throw new BadRequestException({
      message: fallbackMessage,
      detail: graphMessage ?? 'Error no controlado al invocar Microsoft Graph',
      graph: {
        code: graphCode,
        message: graphMessage,
      },
    });
  }
}
