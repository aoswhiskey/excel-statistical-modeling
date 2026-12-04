"""Build a short report from the saved statistical snapshot."""
import json
from pathlib import Path
from report_pdf import Report, plot, number, ACCENT, PALE

ROOT = Path(__file__).resolve().parents[1]

def main():
    data = json.loads((ROOT / 'data/snapshot.json').read_text(encoding='utf-8'))
    ref = data['reference']
    report = Report(ROOT / 'reports/analysis.pdf', 'Статистика и моделирование\nв Excel')
    report.p('В этом проекте я работал с рядом из 300 чисел. Посчитал его основные характеристики, '
             'построил графики и подобрал распределение, с помощью которого можно получить похожий ряд.')
    report.p('Расчёты собрал в Excel: оставил обычные формулы и редактируемые диаграммы. '
             'Результаты дополнительно проверил скриптом на Python.')
    report.h('Что получилось в числах')
    report.table(['Показатель', 'Исходный ряд', 'Модельный ряд'], [
        ['Число значений', str(ref['n']), str(ref['n'])],
        ['Среднее', number(ref['mean'],6), number(ref['generated_mean'],6)],
        ['Выборочная дисперсия', number(ref['variance_sample'],6), number(ref['generated_variance_sample'],6)]], [.44,.28,.28])
    fig, ax = plot(2.55)
    ax.plot(range(1,301), data['source'], color=ACCENT, linewidth=.95)
    ax.set(xlabel='Номер значения', ylabel='Значение ряда', xlim=(1,300))
    ax.grid(axis='y', color=PALE, linewidth=.5)
    report.figure(fig, 'На графике видны редкие большие значения. Они заметно влияют на среднее и дисперсию.')
    report.p('Средние и дисперсии двух рядов получились близкими. Но этого мало, чтобы считать модель хорошей: '
             'мне было важно посмотреть ещё и на распределение значений.')

    report.page('Как я подбирал модель')
    report.p('Я использовал смесь двух экспоненциальных распределений. В одной части чаще получаются небольшие значения, '
             'в другой - редкие большие. Долю второй части задал параметром q = 0,05.')
    report.table(['Параметр модели', 'Значение'], [
        ['Доля медленной ветви, q', '0,05'],
        ['Среднее медленной ветви', number(ref['t1'],6)],
        ['Среднее быстрой ветви', number(ref['t2'],6)],
        ['Корреляция исходного и модельного рядов', number(ref['correlation'],6)]], [.7,.3])
    fig, ax = plot(2.5)
    bins = list(range(0, 341, 20))
    ax.hist([data['source'], data['generated']], bins=bins, color=[ACCENT, '#c2bfb7'], label=['Исходный ряд','Модельный ряд'])
    ax.set(xlabel='Значение', ylabel='Число наблюдений', xlim=(0,340))
    ax.legend(frameon=False, fontsize=9)
    ax.grid(axis='y', color=PALE, linewidth=.5)
    report.figure(fig, 'Основная часть распределения, значения до 340. Полный ряд и все интервалы частот есть в книге.')
    report.h('Что ещё проверял')
    report.p('Я посчитал статистику на отрезках длиной 10, 20, 50, 100, 200 и 300 значений. '
             'Также построил доверительные интервалы и отдельно проверил автокорреляцию обоих рядов.')
    report.p('Из-за редких больших значений оценки на коротких отрезках сильно меняются. '
             'Интервалы здесь приближённые, а совпадение средних и дисперсий само по себе не подтверждает форму распределения.')
    report.p('В книге можно менять q и смотреть, как меняется модель. Числа генератора я зафиксировал, '
             'поэтому при повторном открытии Excel результаты остаются теми же.')
    report.note('Книга: outputs/uir1/statistical_modeling.xlsx. Проверка: python scripts/verify.py.')
    details(report, data)
    report.finish()


def details(report, data):
    from math import sqrt
    from statistics import mean, stdev, correlation
    report.page('Как меняются оценки на коротких отрезках')
    report.p('Я брал первые 10, 20, 50, 100, 200 и 300 значений. Для каждого отрезка считал среднее, '
             'выборочное стандартное отклонение и приближённый 95%-й интервал для среднего.')
    def intervals(values):
        answer = []
        for n,t90,t95,t99 in data['critical_values']:
            part = values[:n]
            average, sd = mean(part), stdev(part)
            half = t95*sd/sqrt(n)
            answer.append([n,number(average,3),number(sd,3),number(average-half,3)+' ... '+number(average+half,3)])
        return answer
    report.h('Исходный ряд')
    report.table(['Число значений','Среднее','Станд. отклонение','Интервал 95%'], intervals(data['source']), [.21,.22,.24,.33])
    report.h('Модельный ряд')
    report.table(['Число значений','Среднее','Станд. отклонение','Интервал 95%'], intervals(data['generated']), [.21,.22,.24,.33])
    report.p('Для интервала использовал t-квантиль с n - 1 степенями свободы и стандартную ошибку среднего. '
             'У ряда есть тяжёлый хвост, поэтому на малых отрезках такой интервал особенно ненадёжен.')
    report.p('На коротких отрезках средние заметно отличаются от оценки по всем 300 значениям. '
             'Я использовал это сравнение, чтобы увидеть влияние объёма данных. Среднее по 300 значениям здесь тоже остаётся оценкой.')

    report.page('Корреляции и проверка модели')
    x,y = data['source'],data['generated']
    lags = list(range(1,16))
    acx = [correlation(x[:-k],x[k:]) for k in lags]
    acy = [correlation(y[:-k],y[k:]) for k in lags]
    report.p('Автокорреляцию я считал отдельно для каждого ряда: сравнивал значения со сдвигом от одного '
             'до 15 шагов, без соединения конца ряда с его началом.')
    fig,ax = plot(2.4)
    ax.plot(lags,acx,color=ACCENT,marker='o',label='Исходный ряд',linewidth=1.5)
    ax.plot(lags,acy,color='#818786',marker='o',label='Модельный ряд',linewidth=1.5)
    bound=1.96/sqrt(len(x))
    ax.axhline(bound,color='#aaa69c',linestyle='--',linewidth=.8)
    ax.axhline(-bound,color='#aaa69c',linestyle='--',linewidth=.8)
    ax.set(xlabel='Сдвиг',ylabel='Корреляция',xticks=[1,3,5,7,9,11,13,15])
    ax.grid(axis='y',color=PALE,linewidth=.5)
    ax.legend(frameon=False,fontsize=9,ncol=2)
    report.figure(fig,'Пунктир - ориентировочная полоса ±1,96 / √300, около ±0,113.')
    report.p('У модельного ряда на 13-м сдвиге корреляция около 0,156 и выходит за эту полосу. '
             'Я сохранил этот результат. По одному такому выходу среди 15 проверок нельзя сделать однозначный вывод о зависимости.')
    report.h('Что означает выбор распределения')
    report.p('Параметры смеси подобраны по первым двум моментам. Доля q = 0,05 задана отдельно: '
             'двух моментов не хватает, чтобы однозначно определить все параметры смеси.')
    report.p('В книге можно менять q в ячейке Model!C9 и сравнивать результаты. Исходные числа остаются теми же, '
             'а фиксированные равномерные числа позволяют повторить один и тот же прогон генератора.')
    report.note('В книге также есть интервалы 90% и 99%, таблица частот и полный ряд из 300 значений.')


if __name__ == '__main__':
    main()
