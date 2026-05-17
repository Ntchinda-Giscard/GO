package main

import "fmt"

func main() {

	months := [...]string{1: "January", 2: "February", 3: "March", 4: "April", 5: "May", 6: "June", 7: "July", 8: "August", 9: "September", 10: "October", 11: "November", 12: "December"}
	ts := make([]byte, len(months))
	fmt.Printf("%v\n", ts)
	Q2 := months[4:7]
	fmt.Println(Q2[:5])
	var runes []rune

	for _, r := range "Hello World" {
		runes = append(runes, r)
	}
	fmt.Printf("%v\n", runes)
	var exampleString []string
	noneEmpty(exampleString)
	var x = []int{1, 2, 3}
	newX, oldX := remove(x, 1)

	fmt.Printf("%v, %v\n", newX, oldX)
	PointerMain()
}

func noneEmpty(strings []string) []string {
	i := 0
	for _, s := range strings {
		if s != "" {
			strings[i] = s
			i++
		}
	}
	return strings[:i]
}

func remove(x []int, i int) ([]int, []int) {
	fmt.Println(x[:i])
	fmt.Println(x[i+1:])
	x = append(x[:i], x[i+1:]...)
	return x[:len(x)-1], x
}
