from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ('repairs', '0022_organization_include_in_future_reports'),
    ]

    operations = [
        migrations.AddField(
            model_name='garbageentry',
            name='oot_wash_1',
            field=models.FloatField(blank=True, null=True, verbose_name='ООТ мойка (1 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='oot_wash_2',
            field=models.FloatField(blank=True, null=True, verbose_name='ООТ мойка (2 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='dorog_och_1',
            field=models.FloatField(blank=True, null=True, verbose_name='дорог очищено (1 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='dorog_och_2',
            field=models.FloatField(blank=True, null=True, verbose_name='дорог очищено (2 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='trot_och_1',
            field=models.FloatField(blank=True, null=True, verbose_name='тр-ров очищено (1 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='trot_och_2',
            field=models.FloatField(blank=True, null=True, verbose_name='тр-ров очищено (2 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='karmany_1',
            field=models.FloatField(blank=True, null=True, verbose_name='карманы (1 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='karmany_2',
            field=models.FloatField(blank=True, null=True, verbose_name='карманы (2 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='pesh_ogr_och_1',
            field=models.FloatField(blank=True, null=True, verbose_name='пеш/огр очищено (1 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='pesh_ogr_och_2',
            field=models.FloatField(blank=True, null=True, verbose_name='пеш/огр очищено (2 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='vetki_m3_1',
            field=models.FloatField(blank=True, null=True, verbose_name='ветки м3 (1 см.)'),
        ),
        migrations.AddField(
            model_name='garbageentry',
            name='vetki_m3_2',
            field=models.FloatField(blank=True, null=True, verbose_name='ветки м3 (2 см.)'),
        ),
    ]
